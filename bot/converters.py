from __future__ import annotations

import logging
import re
import shutil
import subprocess
import tempfile
import uuid
from dataclasses import dataclass, field
from pathlib import Path
from typing import Callable

import pymupdf as fitz  # PyMuPDF
import openpyxl
import pdfplumber
from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor
from docx.table import Table
from docx.text.paragraph import Paragraph
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from pdf2docx import Converter as Pdf2DocxConverter

from .config import (
    CONVERSION_TIMEOUT_SEC,
    IMAGE_INPUT_EXTS,
    LANGUAGES,
    OUTPUT_FORMATS,
    find_libreoffice,
)
from .ocr import OcrPageResult, ocr_image_file, ocr_pdf_pages
from .translator import DocumentTranslator, should_translate

logger = logging.getLogger(__name__)

ProgressCallback = Callable[[str], None]


@dataclass
class ConversionResult:
    output_path: Path
    source_format: str
    target_format: str
    target_lang: str
    output_paths: list[Path] = field(default_factory=list)
    source_pages: int | None = None
    output_pages: int | None = None
    translated_segments: int = 0
    failed_segments: int = 0
    ocr_engine: str | None = None
    translation_backend: str | None = None
    warnings: list[str] = field(default_factory=list)

    def __post_init__(self) -> None:
        if not self.output_paths:
            self.output_paths = [self.output_path]


class ConversionError(RuntimeError):
    """User-friendly error raised during document conversion."""


# ---------------------------------------------------------------------------
# LibreOffice helper
# ---------------------------------------------------------------------------

def libreoffice_convert(
    input_path: Path,
    output_dir: Path,
    target_ext: str,
    timeout: int = CONVERSION_TIMEOUT_SEC,
) -> Path:
    """Convert a document using headless LibreOffice with an isolated user profile."""
    lo_bin = find_libreoffice()
    if not lo_bin:
        raise ConversionError(
            "LibreOffice is not installed on the server. "
            "Install libreoffice-writer and libreoffice-calc to enable PDF/legacy conversions."
        )

    ext = target_ext.lstrip(".")
    output_dir.mkdir(parents=True, exist_ok=True)
    profile_dir = Path(tempfile.mkdtemp(prefix="lo_profile_"))
    try:
        cmd = [
            lo_bin,
            f"-env:UserInstallation=file://{profile_dir}",
            "--headless",
            "--norestore",
            "--convert-to",
            ext,
            "--outdir",
            str(output_dir),
            str(input_path),
        ]
        logger.info("Running LibreOffice: %s -> .%s", input_path.name, ext)
        proc = subprocess.run(
            cmd,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
            timeout=timeout,
            check=False,
        )
        expected = output_dir / f"{input_path.stem}.{ext}"
        if not expected.is_file():
            logger.error(
                "LibreOffice failed (rc=%d)\nstdout: %s\nstderr: %s",
                proc.returncode,
                proc.stdout,
                proc.stderr,
            )
            raise ConversionError(
                f"Failed to convert {input_path.name} to .{ext} via LibreOffice."
            )
        return expected
    except subprocess.TimeoutExpired as exc:
        raise ConversionError(
            f"Conversion timed out after {timeout}s for {input_path.name}."
        ) from exc
    finally:
        shutil.rmtree(profile_dir, ignore_errors=True)


# ---------------------------------------------------------------------------
# DOCX XML & styling helpers
# ---------------------------------------------------------------------------

def _set_run_font_xml(run, font_name: str) -> None:
    """Assign font across ascii, hAnsi, cs (complex scripts like Tamil), and eastAsia."""
    run.font.name = font_name
    r_pr = run._r.get_or_add_rPr()
    r_fonts = r_pr.find(qn("w:rFonts"))
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        r_pr.insert(0, r_fonts)
    r_fonts.set(qn("w:ascii"), font_name)
    r_fonts.set(qn("w:hAnsi"), font_name)
    r_fonts.set(qn("w:cs"), font_name)
    r_fonts.set(qn("w:eastAsia"), font_name)


def _set_doc_default_font(doc: Document, font_name: str) -> None:
    """Set the Normal style font across all script slots for accurate Tamil/Indic rendering."""
    try:
        normal = doc.styles["Normal"]
        normal.font.name = font_name
        r_pr = normal.element.get_or_add_rPr()
        r_fonts = r_pr.find(qn("w:rFonts"))
        if r_fonts is None:
            r_fonts = OxmlElement("w:rFonts")
            r_pr.insert(0, r_fonts)
        r_fonts.set(qn("w:ascii"), font_name)
        r_fonts.set(qn("w:hAnsi"), font_name)
        r_fonts.set(qn("w:cs"), font_name)
        r_fonts.set(qn("w:eastAsia"), font_name)
    except Exception as exc:  # noqa: BLE001
        logger.debug("Could not update Normal style font: %s", exc)


def _set_cell_shading(cell, fill_hex: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), fill_hex)
    tc_pr.append(shd)


def _iter_unique_paragraphs_in_table(table: Table, seen_tcs: set[int]) -> list[Paragraph]:
    """Collect paragraphs inside a table (including nested tables), deduplicating merged cells."""
    paras: list[Paragraph] = []
    for row in table.rows:
        for cell in row.cells:
            tc_id = id(cell._tc)
            if tc_id in seen_tcs:
                continue
            seen_tcs.add(tc_id)
            paras.extend(cell.paragraphs)
            for nested in cell.tables:
                paras.extend(_iter_unique_paragraphs_in_table(nested, seen_tcs))
    return paras


def _collect_all_docx_paragraphs(doc: Document) -> list[Paragraph]:
    """Collect all body, table, header, and footer paragraphs without duplicates."""
    seen_p: set[int] = set()
    seen_tcs: set[int] = set()
    result: list[Paragraph] = []

    def add_para(p: Paragraph) -> None:
        pid = id(p._p)
        if pid not in seen_p:
            seen_p.add(pid)
            result.append(p)

    for p in doc.paragraphs:
        add_para(p)

    for t in doc.tables:
        for p in _iter_unique_paragraphs_in_table(t, seen_tcs):
            add_para(p)

    for section in doc.sections:
        for container in (
            section.header,
            section.first_page_header,
            section.even_page_header,
            section.footer,
            section.first_page_footer,
            section.even_page_footer,
        ):
            if container is None:
                continue
            for p in container.paragraphs:
                add_para(p)
            for t in container.tables:
                for p in _iter_unique_paragraphs_in_table(t, seen_tcs):
                    add_para(p)

    return result


def _replace_paragraph_text_preserving_style(
    paragraph: Paragraph,
    new_text: str,
    font_name: str | None = None,
) -> None:
    """
    Replace paragraph text while keeping its primary formatting and any inline images/drawings.
    Merging text into a single run avoids scrambled word order in SOV languages like Tamil.
    """
    runs = paragraph.runs
    if not runs:
        run = paragraph.add_run(new_text)
        if font_name:
            _set_run_font_xml(run, font_name)
        return

    # Find the first text-bearing run to serve as the style carrier (ignoring drawing-only runs)
    primary_run = None
    for run in runs:
        if run.text.strip():
            primary_run = run
            break
    if primary_run is None:
        primary_run = runs[0]

    # Put the full translated text on the primary run; clear text from other non-drawing runs
    primary_run.text = new_text
    if font_name:
        _set_run_font_xml(primary_run, font_name)

    for run in runs:
        if run is primary_run:
            continue
        # Only blank out text; leave embedded drawings/images untouched!
        if run.text:
            run.text = ""


def translate_docx_inplace(
    src_docx: Path,
    dst_docx: Path,
    translator: DocumentTranslator,
    font_name: str,
    on_status: ProgressCallback | None = None,
) -> None:
    """Translate all paragraphs, tables, headers, and footers inside a DOCX file."""
    doc = Document(str(src_docx))
    paragraphs = _collect_all_docx_paragraphs(doc)

    # Filter paragraphs with translatable text
    targets = [p for p in paragraphs if p.text and should_translate(p.text)]
    if on_status:
        on_status(f"🌐 Translating {len(targets)} text blocks...")

    translator.translate_many([p.text for p in targets])

    for p in targets:
        translated = translator.lookup(p.text)
        _replace_paragraph_text_preserving_style(p, translated, font_name=font_name)

    # Apply target font to document Normal style when using non-Latin script font
    if font_name and font_name != "Noto Sans":
        _set_doc_default_font(doc, font_name)

    # Relax fixed row heights (often set by pdf2docx) so wrapped Tamil text is NEVER clipped
    for table in doc.tables:
        for row in table.rows:
            tr_pr = row._tr.trPr
            if tr_pr is not None:
                tr_h = tr_pr.find(qn("w:trHeight"))
                if tr_h is not None and tr_h.get(qn("w:hRule")) == "exact":
                    tr_h.set(qn("w:hRule"), "atLeast")

    dst_docx.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(dst_docx))


def _count_docx_text(docx_path: Path) -> int:
    doc = Document(str(docx_path))
    paras = _collect_all_docx_paragraphs(doc)
    return sum(len(p.text.strip()) for p in paras)


# ---------------------------------------------------------------------------
# PDF extraction helpers
# ---------------------------------------------------------------------------

def _pdf_text_length(pdf_path: Path) -> int:
    total = 0
    with fitz.open(str(pdf_path)) as pdf:
        for page in pdf:
            total += len(page.get_text("text").strip())
    return total


def _pdf_to_docx_layout(pdf_path: Path, docx_path: Path) -> Path:
    """Convert PDF to DOCX preserving layout/images/tables via pdf2docx, falling back to PyMuPDF."""
    docx_path.parent.mkdir(parents=True, exist_ok=True)
    try:
        cv = Pdf2DocxConverter(str(pdf_path))
        try:
            cv.convert(str(docx_path))
        finally:
            cv.close()
        if docx_path.is_file() and _count_docx_text(docx_path) > 0:
            return docx_path
        logger.warning("pdf2docx produced empty text; falling back to PyMuPDF extractor.")
    except Exception as exc:  # noqa: BLE001
        logger.warning("pdf2docx failed (%s); falling back to PyMuPDF extractor.", exc)

    # Fallback: structured PyMuPDF block extraction
    doc = Document()
    with fitz.open(str(pdf_path)) as pdf:
        for page_idx, page in enumerate(pdf):
            if page_idx > 0:
                doc.add_page_break()
            blocks = page.get_text("blocks")
            # Sort top-to-bottom, left-to-right
            blocks.sort(key=lambda b: (round(b[1], 1), round(b[0], 1)))
            for block in blocks:
                if block[6] != 0:  # skip non-text blocks
                    continue
                text = block[4].strip()
                if not text:
                    continue
                # Collapse stray single newlines inside wrapped lines while preserving blank lines
                cleaned = re.sub(r"(?<!\n)\n(?!\n)", " ", text)
                cleaned = re.sub(r"[ \t]+", " ", cleaned).strip()
                if cleaned:
                    doc.add_paragraph(cleaned)
    doc.save(str(docx_path))
    return docx_path


# ---------------------------------------------------------------------------
# XLSX styling & translation helpers
# ---------------------------------------------------------------------------

_HEADER_FILL = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
_ALT_ROW_FILL = PatternFill(start_color="F2F6FA", end_color="F2F6FA", fill_type="solid")
_THIN_SIDE = Side(border_style="thin", color="CBD5E1")
_CELL_BORDER = Border(left=_THIN_SIDE, right=_THIN_SIDE, top=_THIN_SIDE, bottom=_THIN_SIDE)


def _safe_sheet_title(raw: str, existing: set[str]) -> str:
    """Sanitize Excel sheet title (max 31 chars, no forbidden chars, unique)."""
    cleaned = re.sub(r"[\\/*?:\[\]]", "_", raw).strip() or "Sheet"
    base = cleaned[:28]
    candidate = cleaned[:31]
    counter = 1
    while candidate in existing:
        suffix = f"_{counter}"
        candidate = f"{base[: 31 - len(suffix)]}{suffix}"
        counter += 1
    existing.add(candidate)
    return candidate


def _auto_fit_worksheet(ws, font_name: str | None = None, min_width: int = 12, max_width: int = 50) -> None:
    """Adjust column widths based on cell text length and configure clean print layout."""
    for col_idx in range(1, ws.max_column + 1):
        max_len = 0
        for row_idx in range(1, min(ws.max_row + 1, 200)):
            val = ws.cell(row=row_idx, column=col_idx).value
            if val is None:
                continue
            text = str(val)
            # Tamil/Indic glyphs tend to render slightly wider than ASCII
            weight = 1.35 if font_name and font_name != "Noto Sans" else 1.15
            longest_line = max((len(line) for line in text.splitlines()), default=0)
            max_len = max(max_len, int(longest_line * weight))
        col_letter = get_column_letter(col_idx)
        ws.column_dimensions[col_letter].width = max(min_width, min(max_width, max_len + 4))

    # Clean PDF export settings (fit all columns onto 1 page wide)
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    if ws.max_column >= 5:
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    else:
        ws.page_setup.orientation = ws.ORIENTATION_PORTRAIT


def _style_generated_sheet(ws, font_name: str, has_header: bool = True) -> None:
    """Apply clean table styling to a newly generated Excel worksheet."""
    for row_idx in range(1, ws.max_row + 1):
        is_header = has_header and row_idx == 1
        for col_idx in range(1, ws.max_column + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.border = _CELL_BORDER
            if is_header:
                cell.fill = _HEADER_FILL
                cell.font = Font(name=font_name, bold=True, color="FFFFFF", size=11)
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            else:
                if row_idx % 2 == 1:
                    cell.fill = _ALT_ROW_FILL
                cell.font = Font(name=font_name, size=10, color="111827")
                cell.alignment = Alignment(vertical="top", wrap_text=True)
    if has_header and ws.max_row >= 1:
        ws.row_dimensions[1].height = 24
        ws.freeze_panes = "A2"
    _auto_fit_worksheet(ws, font_name=font_name)


def translate_xlsx_inplace(
    src_xlsx: Path,
    dst_xlsx: Path,
    translator: DocumentTranslator | None,
    font_name: str,
    on_status: ProgressCallback | None = None,
) -> None:
    """Translate string cells inside an Excel workbook while keeping formulas & layout intact."""
    wb = openpyxl.load_workbook(str(src_xlsx), data_only=False)

    if translator is not None:
        strings_to_translate: list[str] = []
        target_cells = []
        for ws in wb.worksheets:
            for row in ws.iter_rows():
                for cell in row:
                    if isinstance(cell.value, str) and should_translate(cell.value):
                        strings_to_translate.append(cell.value)
                        target_cells.append(cell)

        if on_status:
            on_status(f"🌐 Translating {len(target_cells)} spreadsheet cells...")

        translator.translate_many(strings_to_translate)

        for cell in target_cells:
            original = cell.value
            translated = translator.lookup(original)
            cell.value = translated
            # Update font so Tamil/Indic renders cleanly in Excel & LibreOffice PDF export
            if font_name and font_name != "Noto Sans":
                old_f = cell.font
                cell.font = Font(
                    name=font_name,
                    size=old_f.size or 10,
                    bold=old_f.bold,
                    italic=old_f.italic,
                    underline=old_f.underline,
                    color=old_f.color,
                )
            old_align = cell.alignment
            cell.alignment = Alignment(
                horizontal=old_align.horizontal,
                vertical=old_align.vertical or "center",
                wrap_text=True,
                text_rotation=old_align.text_rotation,
                indent=old_align.indent,
            )

        # Also update sheet names if helpful? Keep original safe names if formulas reference them!
        # (Changing sheet names breaks cross-sheet formulas like =Sheet1!A1.)

    for ws in wb.worksheets:
        _auto_fit_worksheet(ws, font_name=font_name)

    dst_xlsx.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(dst_xlsx))


def _pdf_to_xlsx(pdf_path: Path, xlsx_path: Path, font_name: str) -> Path:
    """Extract tables (via pdfplumber) or structured lines (via PyMuPDF) into an Excel workbook."""
    wb = openpyxl.Workbook()
    # Remove default sheet after creating at least one real sheet
    default_ws = wb.active
    used_titles: set[str] = set()
    table_count = 0

    with pdfplumber.open(str(pdf_path)) as pdf:
        for page_num, page in enumerate(pdf.pages, start=1):
            tables = page.extract_tables() or []
            for t_idx, table in enumerate(tables, start=1):
                cleaned_rows = [
                    [("" if c is None else str(c).strip()) for c in row]
                    for row in table
                    if row and any(c is not None and str(c).strip() for c in row)
                ]
                if not cleaned_rows:
                    continue
                table_count += 1
                title = _safe_sheet_title(f"Page{page_num}_Table{t_idx}", used_titles)
                ws = wb.create_sheet(title=title)
                for row in cleaned_rows:
                    ws.append(row)
                _style_generated_sheet(ws, font_name=font_name, has_header=True)

    if table_count == 0:
        # No detected tables -> fall back to page + line text table
        ws = wb.create_sheet(title=_safe_sheet_title("Extracted_Text", used_titles))
        ws.append(["Page", "Content"])
        with fitz.open(str(pdf_path)) as pdf:
            for page_num, page in enumerate(pdf, start=1):
                text = page.get_text("text")
                for line in text.splitlines():
                    cleaned = line.strip()
                    if cleaned:
                        ws.append([page_num, cleaned])
        _style_generated_sheet(ws, font_name=font_name, has_header=True)
        ws.column_dimensions["A"].width = 10
        ws.column_dimensions["B"].width = 80

    if default_ws.title in wb.sheetnames and len(wb.sheetnames) > 1:
        wb.remove(default_ws)

    xlsx_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(xlsx_path))
    return xlsx_path


def _docx_to_xlsx(docx_path: Path, xlsx_path: Path, font_name: str) -> Path:
    """Convert Word tables (or paragraphs if no tables) into an Excel workbook."""
    doc = Document(str(docx_path))
    wb = openpyxl.Workbook()
    default_ws = wb.active
    used_titles: set[str] = set()

    if doc.tables:
        for idx, table in enumerate(doc.tables, start=1):
            ws = wb.create_sheet(title=_safe_sheet_title(f"Table_{idx}", used_titles))
            for row in table.rows:
                ws.append([cell.text.strip() for cell in row.cells])
            _style_generated_sheet(ws, font_name=font_name, has_header=True)

    # Also capture body paragraphs if present (so content isn't lost when docx has text + tables)
    body_paras = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
    if body_paras:
        sheet_title = "Text_Content" if doc.tables else "Document_Content"
        ws = wb.create_sheet(title=_safe_sheet_title(sheet_title, used_titles))
        ws.append(["#", "Paragraph"])
        for i, text in enumerate(body_paras, start=1):
            ws.append([i, text])
        _style_generated_sheet(ws, font_name=font_name, has_header=True)
        ws.column_dimensions["A"].width = 8
        ws.column_dimensions["B"].width = 85

    if len(wb.sheetnames) > 1 and default_ws.title in wb.sheetnames:
        wb.remove(default_ws)

    xlsx_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(xlsx_path))
    return xlsx_path


def _xlsx_to_docx(xlsx_path: Path, docx_path: Path, font_name: str) -> Path:
    """Render each Excel worksheet as a styled Word table (landscape for wide sheets)."""
    wb = openpyxl.load_workbook(str(xlsx_path), data_only=True)
    doc = Document()
    _set_doc_default_font(doc, font_name)

    for s_idx, ws in enumerate(wb.worksheets):
        # Gather non-empty bounding box
        rows_data: list[list[str]] = []
        max_cols = 0
        for row in ws.iter_rows(values_only=True):
            vals = ["" if v is None else str(v).strip() for v in row]
            if any(vals):
                # Trim trailing empty cells per row
                while vals and vals[-1] == "":
                    vals.pop()
                rows_data.append(vals)
                max_cols = max(max_cols, len(vals))

        if not rows_data or max_cols == 0:
            continue

        if s_idx > 0:
            section = doc.add_section()
        else:
            section = doc.sections[0]

        if max_cols >= 5:
            section.orientation = WD_ORIENT.LANDSCAPE
            section.page_width = Inches(11.69)
            section.page_height = Inches(8.27)
        else:
            section.orientation = WD_ORIENT.PORTRAIT
            section.page_width = Inches(8.27)
            section.page_height = Inches(11.69)
        section.left_margin = Inches(0.5)
        section.right_margin = Inches(0.5)
        section.top_margin = Inches(0.6)
        section.bottom_margin = Inches(0.6)

        heading = doc.add_heading(ws.title, level=2)
        for run in heading.runs:
            _set_run_font_xml(run, font_name)

        table = doc.add_table(rows=len(rows_data), cols=max_cols)
        table.style = "Table Grid"
        table.alignment = WD_TABLE_ALIGNMENT.CENTER

        for r_idx, row_vals in enumerate(rows_data):
            row_cells = table.rows[r_idx].cells
            is_header = r_idx == 0
            for c_idx in range(max_cols):
                val = row_vals[c_idx] if c_idx < len(row_vals) else ""
                cell = row_cells[c_idx]
                p = cell.paragraphs[0]
                p.paragraph_format.space_before = Pt(2)
                p.paragraph_format.space_after = Pt(2)
                run = p.add_run(val)
                run.font.size = Pt(9.5 if max_cols <= 6 else 8.0)
                if is_header:
                    run.bold = True
                    run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
                    _set_cell_shading(cell, "1F4E78")
                elif r_idx % 2 == 0:
                    _set_cell_shading(cell, "F2F6FA")
                _set_run_font_xml(run, font_name)

    docx_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(docx_path))
    return docx_path


# ---------------------------------------------------------------------------
# OCR output builders
# ---------------------------------------------------------------------------

def _ocr_pages_to_docx(
    pages: list[OcrPageResult],
    docx_path: Path,
    font_name: str,
) -> Path:
    """Build a cleanly formatted Word document from OCR page results (text + tables)."""
    doc = Document()
    _set_doc_default_font(doc, font_name)

    for page_idx, page in enumerate(pages, start=1):
        if page_idx > 1:
            doc.add_page_break()
        if len(pages) > 1:
            heading = doc.add_heading(f"Page {page_idx}", level=2)
            for run in heading.runs:
                _set_run_font_xml(run, font_name)

        if page.tables:
            for table_data in page.tables:
                if not table_data:
                    continue
                max_cols = max(len(r) for r in table_data)
                table = doc.add_table(rows=len(table_data), cols=max_cols)
                table.style = "Table Grid"
                table.alignment = WD_TABLE_ALIGNMENT.CENTER
                for r_idx, row_vals in enumerate(table_data):
                    is_header = r_idx == 0
                    for c_idx in range(max_cols):
                        val = row_vals[c_idx] if c_idx < len(row_vals) else ""
                        cell = table.rows[r_idx].cells[c_idx]
                        p = cell.paragraphs[0]
                        run = p.add_run(val)
                        run.font.size = Pt(10)
                        if is_header:
                            run.bold = True
                            run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
                            _set_cell_shading(cell, "1F4E78")
                        elif r_idx % 2 == 0:
                            _set_cell_shading(cell, "F2F6FA")
                        _set_run_font_xml(run, font_name)
            doc.add_paragraph("")

        # Add paragraph lines (skip blank runs)
        if page.text.strip():
            blocks = re.split(r"\n{2,}", page.text.strip())
            for block in blocks:
                lines = [ln.strip() for ln in block.splitlines() if ln.strip()]
                if not lines:
                    continue
                p = doc.add_paragraph()
                run = p.add_run("\n".join(lines))
                run.font.size = Pt(11)
                _set_run_font_xml(run, font_name)

    docx_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(docx_path))
    return docx_path


def _ocr_pages_to_xlsx(
    pages: list[OcrPageResult],
    xlsx_path: Path,
    font_name: str,
) -> Path:
    """Build a styled Excel workbook from OCR page results (detected tables + extracted lines)."""
    wb = openpyxl.Workbook()
    default_ws = wb.active
    used_titles: set[str] = set()
    table_count = 0

    for page_idx, page in enumerate(pages, start=1):
        for t_idx, table_data in enumerate(page.tables, start=1):
            if not table_data:
                continue
            table_count += 1
            title = _safe_sheet_title(f"Page{page_idx}_Table{t_idx}", used_titles)
            ws = wb.create_sheet(title=title)
            for row in table_data:
                ws.append(row)
            _style_generated_sheet(ws, font_name=font_name, has_header=True)

    # Always include full extracted text lines sheet if no tables were found (or alongside tables)
    text_lines: list[tuple[int, int, str]] = []
    for page_idx, page in enumerate(pages, start=1):
        line_no = 0
        for raw_line in page.text.splitlines():
            cleaned = raw_line.strip()
            if cleaned:
                line_no += 1
                text_lines.append((page_idx, line_no, cleaned))

    if text_lines and (table_count == 0 or len(pages) > 0):
        sheet_title = "OCR_Text" if table_count > 0 else "Extracted_Text"
        ws = wb.create_sheet(title=_safe_sheet_title(sheet_title, used_titles))
        ws.append(["Page", "Line", "Extracted Text"])
        for page_idx, line_no, txt in text_lines:
            ws.append([page_idx, line_no, txt])
        _style_generated_sheet(ws, font_name=font_name, has_header=True)
        ws.column_dimensions["A"].width = 8
        ws.column_dimensions["B"].width = 8
        ws.column_dimensions["C"].width = 75

    if len(wb.sheetnames) > 1 and default_ws.title in wb.sheetnames:
        wb.remove(default_ws)

    xlsx_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(xlsx_path))
    return xlsx_path


# ---------------------------------------------------------------------------
# Page count matching & JPG rendering helpers
# ---------------------------------------------------------------------------

def _pdf_page_count(pdf_path: Path) -> int:
    """Return exact page count of a PDF file."""
    with fitz.open(str(pdf_path)) as pdf:
        return len(pdf)


def _set_table_cell_margins(table: Table, top_dxa: int, bottom_dxa: int, left_dxa: int, right_dxa: int) -> None:
    """Compact table cell padding (in twips/dxa) so translated Tamil tables stay on the same page."""
    tbl_pr = table._tbl.tblPr
    if tbl_pr is None:
        return
    old = tbl_pr.find(qn("w:tblCellMar"))
    if old is not None:
        tbl_pr.remove(old)
    cell_mar = OxmlElement("w:tblCellMar")
    for side, val in (("top", top_dxa), ("bottom", bottom_dxa), ("left", left_dxa), ("right", right_dxa)):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:w"), str(val))
        el.set(qn("w:type"), "dxa")
        cell_mar.append(el)
    tbl_pr.append(cell_mar)


def _tighten_docx_for_page_fit(
    src_docx: Path,
    dst_docx: Path,
    font_scale: float,
    line_spacing: float,
    margin_v_in: float,
    margin_h_in: float,
    pad_v_dxa: int,
) -> Path:
    """Create a slightly tighter copy of a DOCX to fit translated Tamil text onto the original page count."""
    doc = Document(str(src_docx))

    # Adjust page margins gently (never expand existing narrower margins)
    for section in doc.sections:
        if section.top_margin is None or section.top_margin.inches > margin_v_in:
            section.top_margin = Inches(margin_v_in)
        if section.bottom_margin is None or section.bottom_margin.inches > margin_v_in:
            section.bottom_margin = Inches(margin_v_in)
        if section.left_margin is None or section.left_margin.inches > margin_h_in:
            section.left_margin = Inches(margin_h_in)
        if section.right_margin is None or section.right_margin.inches > margin_h_in:
            section.right_margin = Inches(margin_h_in)

    # Tighten Normal style base size slightly
    try:
        normal = doc.styles["Normal"]
        base_pt = normal.font.size.pt if normal.font.size else 11.0
        new_base = max(6.5, base_pt * font_scale)
        normal.font.size = Pt(new_base)
    except Exception:  # noqa: BLE001
        new_base = max(6.5, 11.0 * font_scale)

    all_paras = _collect_all_docx_paragraphs(doc)
    for p in all_paras:
        pf = p.paragraph_format
        if pf.space_before and pf.space_before.pt > 2:
            pf.space_before = Pt(max(0.0, pf.space_before.pt * 0.55))
        if pf.space_after and pf.space_after.pt > 2:
            pf.space_after = Pt(max(0.0, pf.space_after.pt * 0.55))
        pf.line_spacing = line_spacing

        for run in p.runs:
            cur_pt = run.font.size.pt if run.font.size else None
            if cur_pt is not None:
                run.font.size = Pt(max(6.5, cur_pt * font_scale))
            else:
                run.font.size = Pt(new_base)

    # Compact table padding & prevent overly tall fixed row heights from pushing tables to next page
    for table in doc.tables:
        _set_table_cell_margins(table, pad_v_dxa, pad_v_dxa, 60, 60)
        for row in table.rows:
            tr_pr = row._tr.trPr
            if tr_pr is not None:
                tr_h = tr_pr.find(qn("w:trHeight"))
                if tr_h is not None:
                    h_val = tr_h.get(qn("w:val"))
                    if h_val and h_val.isdigit():
                        scaled = max(180, int(int(h_val) * font_scale))
                        tr_h.set(qn("w:val"), str(scaled))
                    if tr_h.get(qn("w:hRule")) == "exact":
                        tr_h.set(qn("w:hRule"), "atLeast")

    dst_docx.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(dst_docx))
    return dst_docx


def _render_docx_matching_pages(
    docx_path: Path,
    out_dir: Path,
    target_pages: int | None,
    fitted_docx_out: Path | None = None,
    on_status: ProgressCallback | None = None,
) -> tuple[Path, int]:
    """
    Render DOCX -> PDF via LibreOffice.
    If target_pages is given and translated text overflows onto extra pages,
    iteratively tighten fonts/spacing/margins until output matches target_pages.
    """
    out_dir.mkdir(parents=True, exist_ok=True)
    pdf_path = libreoffice_convert(docx_path, out_dir / "pass0", "pdf")
    actual_pages = _pdf_page_count(pdf_path)

    if fitted_docx_out is not None and fitted_docx_out != docx_path:
        shutil.copy2(docx_path, fitted_docx_out)

    if not target_pages or target_pages <= 0 or actual_pages <= target_pages:
        return pdf_path, actual_pages

    # Progressive tightening passes to fit exact original page count
    passes = [
        (0.90, 1.05, 0.45, 0.50, 40),
        (0.82, 1.00, 0.35, 0.40, 28),
        (0.74, 0.96, 0.30, 0.35, 18),
        (0.66, 0.92, 0.25, 0.30, 12),
    ]
    for idx, (f_scale, l_space, mv, mh, pad_v) in enumerate(passes, start=1):
        if on_status:
            on_status(f"📐 Fitting layout to match original {target_pages} page(s) (pass {idx})...")
        cand_docx = out_dir / f"fit_{idx}.docx"
        _tighten_docx_for_page_fit(docx_path, cand_docx, f_scale, l_space, mv, mh, pad_v)
        cand_pdf = libreoffice_convert(cand_docx, out_dir / f"pass{idx}", "pdf")
        cand_pages = _pdf_page_count(cand_pdf)
        logger.info(
            "Page-fit pass %d (scale=%.2f): %d pages (target=%d)",
            idx,
            f_scale,
            cand_pages,
            target_pages,
        )
        pdf_path = cand_pdf
        actual_pages = cand_pages
        if fitted_docx_out is not None:
            shutil.copy2(cand_docx, fitted_docx_out)
        if actual_pages <= target_pages:
            break

    return pdf_path, actual_pages


def _pdf_to_jpg_pages(
    pdf_path: Path,
    out_dir: Path,
    original_filename: str,
    target_lang: str,
    dpi: int = 200,
) -> list[Path]:
    """Render every page of a PDF to high-quality RGB JPG image(s)."""
    out_dir.mkdir(parents=True, exist_ok=True)
    stem = re.sub(r"[^\w\-. ]+", "_", Path(original_filename).stem).strip()[:55] or "document"
    lang_suffix = f"_{target_lang}" if target_lang and target_lang != "none" else ""
    paths: list[Path] = []
    with fitz.open(str(pdf_path)) as pdf:
        total = len(pdf)
        for idx, page in enumerate(pdf, start=1):
            pix = page.get_pixmap(dpi=dpi, colorspace=fitz.csRGB, alpha=False)
            if total == 1:
                jpg_name = f"{stem}{lang_suffix}.jpg"
            else:
                jpg_name = f"{stem}{lang_suffix}_page{idx}.jpg"
            jpg_path = out_dir / jpg_name
            pix.save(str(jpg_path), jpg_quality=92)
            paths.append(jpg_path)
    return paths


def _prepare_excel_for_pdf(xlsx_path: Path, one_page_per_sheet_limit: int = 60) -> None:
    """Configure print setup so small/medium sheets fit cleanly onto 1 page each without awkward splitting."""
    wb = openpyxl.load_workbook(str(xlsx_path), data_only=False)
    for ws in wb.worksheets:
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth = 1
        if ws.max_row <= one_page_per_sheet_limit:
            ws.page_setup.fitToHeight = 1
        else:
            ws.page_setup.fitToHeight = 0
        ws.page_setup.orientation = (
            ws.ORIENTATION_LANDSCAPE if ws.max_column >= 5 else ws.ORIENTATION_PORTRAIT
        )
    wb.save(str(xlsx_path))


def _convert_ocr_pages(
    pages: list[OcrPageResult],
    target_format: str,
    final_output: Path,
    original_filename: str,
    target_lang: str,
    job_dir: Path,
    translator: DocumentTranslator | None,
    font_name: str,
    on_status: ProgressCallback | None = None,
) -> tuple[list[Path], int | None]:
    """
    Convert OCR results into PDF, Word (.docx), Excel (.xlsx), or JPG (.jpg),
    preserving exact 1:1 page count from the uploaded image / scanned PDF.
    """
    effective_font = font_name or "Noto Sans Tamil"
    expected_pages = len(pages)

    if target_format == "xlsx":
        raw_xlsx = job_dir / "ocr_raw.xlsx"
        _ocr_pages_to_xlsx(pages, raw_xlsx, effective_font)
        if translator is not None:
            translate_xlsx_inplace(raw_xlsx, final_output, translator, effective_font, on_status)
        else:
            shutil.copy2(raw_xlsx, final_output)
        return [final_output], None

    raw_docx = job_dir / "ocr_raw.docx"
    _ocr_pages_to_docx(pages, raw_docx, effective_font)
    work_docx = raw_docx
    if translator is not None:
        work_docx = job_dir / "ocr_trans.docx"
        translate_docx_inplace(raw_docx, work_docx, translator, effective_font, on_status)

    if target_format == "docx":
        # Fit Word document so page count matches uploaded image(s)/scanned PDF pages
        _, actual_pages = _render_docx_matching_pages(
            work_docx,
            job_dir / "docx_fit",
            target_pages=expected_pages,
            fitted_docx_out=final_output,
            on_status=on_status,
        )
        return [final_output], actual_pages

    # target_format in ("pdf", "jpg")
    if on_status:
        on_status("🖨️ Rendering PDF with Tamil/English fonts (matching page count)...")
    rendered_pdf, actual_pages = _render_docx_matching_pages(
        work_docx,
        job_dir / "pdf_fit",
        target_pages=expected_pages,
        on_status=on_status,
    )

    if target_format == "pdf":
        shutil.move(str(rendered_pdf), str(final_output))
        return [final_output], actual_pages

    # target_format == "jpg"
    if on_status:
        on_status("🖼️ Exporting pages as JPG image(s)...")
    jpg_paths = _pdf_to_jpg_pages(
        rendered_pdf, job_dir / "jpg_out", original_filename, target_lang
    )
    return jpg_paths, len(jpg_paths)


# ---------------------------------------------------------------------------
# Main orchestrator
# ---------------------------------------------------------------------------

def build_output_filename(original_name: str, target_format: str, target_lang: str) -> str:
    """Create a clean, readable output filename e.g. invoice_ta.docx."""
    stem = Path(original_name).stem
    stem = re.sub(r"[^\w\-. ]+", "_", stem).strip() or "document"
    stem = stem[:60]
    ext = OUTPUT_FORMATS[target_format].ext
    if target_lang and target_lang != "none":
        return f"{stem}_{target_lang}{ext}"
    return f"{stem}_converted{ext}"


def convert_and_translate(
    input_path: Path,
    original_filename: str,
    target_format: str,
    target_lang: str,
    work_dir: Path,
    on_status: ProgressCallback | None = None,
    ocr_mode: str = "pr_tam_eng",
) -> ConversionResult:
    """
    Convert and optionally translate a PDF, Word (.docx/.doc), Excel (.xlsx/.xls),
    or Image (.jpg/.png/.webp/.bmp/.tiff — printed or handwritten Tamil/English via OCR)
    into PDF, Word (.docx), Excel (.xlsx), or JPG (.jpg), preserving the exact same page count.
    """
    if target_format not in OUTPUT_FORMATS:
        raise ConversionError(f"Unsupported output format: {target_format}")
    if target_lang not in LANGUAGES:
        raise ConversionError(f"Unsupported target language: {target_lang}")

    src_ext = input_path.suffix.lower()
    lang_info = LANGUAGES[target_lang]
    font_name = lang_info.font_name
    do_translate = target_lang != "none"
    translator = DocumentTranslator(target_lang=target_lang) if do_translate else None
    warnings: list[str] = []
    ocr_engine_used: str | None = None
    source_pages: int | None = None
    output_pages: int | None = None
    output_paths: list[Path] = []

    job_dir = work_dir / f"job_{uuid.uuid4().hex[:8]}"
    job_dir.mkdir(parents=True, exist_ok=True)
    out_filename = build_output_filename(original_filename, target_format, target_lang)
    final_output = job_dir / out_filename

    # ------------------------------------------------------------------
    # Source: Image (OCR — Tamil & English, printed or handwritten)
    # ------------------------------------------------------------------
    if src_ext in IMAGE_INPUT_EXTS:
        source_pages = 1
        if on_status:
            on_status("🔎 Running OCR to read text from image...")
        ocr_page = ocr_image_file(input_path, ocr_mode=ocr_mode)
        ocr_engine_used = ocr_page.engine_used
        warnings.extend(ocr_page.warnings)
        if not ocr_page.text.strip() and not ocr_page.tables:
            raise ConversionError(
                "Could not detect any readable text in this image. "
                "Try a clearer, well-lit photo with sharper text."
            )
        output_paths, output_pages = _convert_ocr_pages(
            pages=[ocr_page],
            target_format=target_format,
            final_output=final_output,
            original_filename=original_filename,
            target_lang=target_lang,
            job_dir=job_dir,
            translator=translator,
            font_name=font_name,
            on_status=on_status,
        )
        if translator and translator.failed_count > 0:
            warnings.append(
                f"{translator.failed_count} text segment(s) could not be translated and were kept in the original language."
            )
        return ConversionResult(
            output_path=output_paths[0],
            output_paths=output_paths,
            source_format="IMAGE (OCR)",
            target_format=target_format,
            target_lang=target_lang,
            source_pages=source_pages,
            output_pages=output_pages,
            translated_segments=translator.translated_count if translator else 0,
            failed_segments=translator.failed_count if translator else 0,
            ocr_engine=ocr_engine_used,
            translation_backend=translator.backend_used if translator else None,
            warnings=warnings,
        )

    # Normalize legacy formats (.doc -> .docx, .xls -> .xlsx)
    working_src = input_path
    if src_ext == ".doc":
        if on_status:
            on_status("🔄 Converting legacy .doc to .docx...")
        working_src = libreoffice_convert(input_path, job_dir / "norm", "docx")
        src_ext = ".docx"
    elif src_ext == ".xls":
        if on_status:
            on_status("🔄 Converting legacy .xls to .xlsx...")
        working_src = libreoffice_convert(input_path, job_dir / "norm", "xlsx")
        src_ext = ".xlsx"

    # Measure original page count for 1:1 page preservation
    if src_ext == ".pdf":
        source_pages = _pdf_page_count(working_src)
    elif src_ext == ".docx" and target_format in ("pdf", "jpg", "docx") and do_translate:
        orig_pdf = libreoffice_convert(working_src, job_dir / "orig_measure", "pdf")
        source_pages = _pdf_page_count(orig_pdf)

    # Automatic OCR fallback for scanned / image-only PDFs
    if src_ext == ".pdf" and _pdf_text_length(working_src) < 15:
        if on_status:
            on_status("🔎 Scanned PDF detected — running OCR (Tamil + English)...")
        ocr_pages = ocr_pdf_pages(
            pdf_path=working_src,
            temp_dir=job_dir / "ocr_pages",
            ocr_mode=ocr_mode,
            on_status=on_status,
        )
        if ocr_pages:
            ocr_engine_used = ocr_pages[0].engine_used
            seen_w: set[str] = set()
            for p in ocr_pages:
                for w in p.warnings:
                    if w not in seen_w:
                        seen_w.add(w)
                        warnings.append(w)
        has_any_text = any(p.text.strip() or p.tables for p in ocr_pages)
        if has_any_text:
            output_paths, output_pages = _convert_ocr_pages(
                pages=ocr_pages,
                target_format=target_format,
                final_output=final_output,
                original_filename=original_filename,
                target_lang=target_lang,
                job_dir=job_dir,
                translator=translator,
                font_name=font_name,
                on_status=on_status,
            )
            if translator and translator.failed_count > 0:
                warnings.append(
                    f"{translator.failed_count} text segment(s) could not be translated and were kept in the original language."
                )
            return ConversionResult(
                output_path=output_paths[0],
                output_paths=output_paths,
                source_format="SCANNED PDF (OCR)",
                target_format=target_format,
                target_lang=target_lang,
                source_pages=source_pages,
                output_pages=output_pages,
                translated_segments=translator.translated_count if translator else 0,
                failed_segments=translator.failed_count if translator else 0,
                ocr_engine=ocr_engine_used,
                translation_backend=translator.backend_used if translator else None,
                warnings=warnings,
            )
        warnings.append(
            "No selectable text or readable OCR text was found in this PDF."
        )

    # ------------------------------------------------------------------
    # Source: PDF
    # ------------------------------------------------------------------
    if src_ext == ".pdf":
        if target_format == "pdf":
            if not do_translate:
                shutil.copy2(working_src, final_output)
                output_pages = source_pages
            else:
                if on_status:
                    on_status("📄 Extracting PDF layout to editable document...")
                inter_docx = _pdf_to_docx_layout(working_src, job_dir / "inter.docx")
                trans_docx = job_dir / "inter_trans.docx"
                assert translator is not None
                translate_docx_inplace(inter_docx, trans_docx, translator, font_name, on_status)
                if on_status:
                    on_status("🖨️ Rendering translated PDF (matching page count)...")
                rendered, output_pages = _render_docx_matching_pages(
                    trans_docx, job_dir / "pdf_fit", target_pages=source_pages, on_status=on_status
                )
                shutil.move(str(rendered), str(final_output))
            output_paths = [final_output]

        elif target_format == "jpg":
            pdf_for_jpg = working_src
            if do_translate:
                if on_status:
                    on_status("📄 Extracting PDF layout for translation...")
                inter_docx = _pdf_to_docx_layout(working_src, job_dir / "inter.docx")
                trans_docx = job_dir / "inter_trans.docx"
                assert translator is not None
                translate_docx_inplace(inter_docx, trans_docx, translator, font_name, on_status)
                pdf_for_jpg, output_pages = _render_docx_matching_pages(
                    trans_docx, job_dir / "pdf_fit", target_pages=source_pages, on_status=on_status
                )
            else:
                output_pages = source_pages
            if on_status:
                on_status("🖼️ Exporting PDF pages as JPG image(s)...")
            output_paths = _pdf_to_jpg_pages(
                pdf_for_jpg, job_dir / "jpg_out", original_filename, target_lang
            )
            output_pages = len(output_paths)

        elif target_format == "docx":
            if on_status:
                on_status("📝 Converting PDF to Word (.docx)...")
            inter_docx = _pdf_to_docx_layout(working_src, job_dir / "inter.docx")
            if do_translate:
                trans_docx = job_dir / "inter_trans.docx"
                assert translator is not None
                translate_docx_inplace(inter_docx, trans_docx, translator, font_name, on_status)
                _, output_pages = _render_docx_matching_pages(
                    trans_docx,
                    job_dir / "docx_fit",
                    target_pages=source_pages,
                    fitted_docx_out=final_output,
                    on_status=on_status,
                )
            else:
                shutil.copy2(inter_docx, final_output)
                output_pages = source_pages
            output_paths = [final_output]

        elif target_format == "xlsx":
            if on_status:
                on_status("📊 Extracting PDF tables/text to Excel (.xlsx)...")
            inter_xlsx = _pdf_to_xlsx(working_src, job_dir / "inter.xlsx", font_name)
            if do_translate:
                assert translator is not None
                translate_xlsx_inplace(inter_xlsx, final_output, translator, font_name, on_status)
            else:
                shutil.copy2(inter_xlsx, final_output)
            output_paths = [final_output]

    # ------------------------------------------------------------------
    # Source: Word (.docx)
    # ------------------------------------------------------------------
    elif src_ext == ".docx":
        if target_format == "docx":
            if do_translate:
                trans_docx = job_dir / "word_trans.docx"
                assert translator is not None
                translate_docx_inplace(working_src, trans_docx, translator, font_name, on_status)
                _, output_pages = _render_docx_matching_pages(
                    trans_docx,
                    job_dir / "docx_fit",
                    target_pages=source_pages,
                    fitted_docx_out=final_output,
                    on_status=on_status,
                )
            else:
                shutil.copy2(working_src, final_output)
            output_paths = [final_output]

        elif target_format in ("pdf", "jpg"):
            source_for_pdf = working_src
            if do_translate:
                assert translator is not None
                source_for_pdf = job_dir / "word_trans.docx"
                translate_docx_inplace(working_src, source_for_pdf, translator, font_name, on_status)
            if on_status:
                on_status("🖨️ Exporting Word document to PDF (matching page count)...")
            rendered, output_pages = _render_docx_matching_pages(
                source_for_pdf,
                job_dir / "pdf_fit",
                target_pages=source_pages if do_translate else None,
                on_status=on_status,
            )
            if source_pages is None:
                source_pages = output_pages
            if target_format == "pdf":
                shutil.move(str(rendered), str(final_output))
                output_paths = [final_output]
            else:
                if on_status:
                    on_status("🖼️ Exporting pages as JPG image(s)...")
                output_paths = _pdf_to_jpg_pages(
                    rendered, job_dir / "jpg_out", original_filename, target_lang
                )
                output_pages = len(output_paths)

        elif target_format == "xlsx":
            source_for_xlsx = working_src
            if do_translate:
                assert translator is not None
                source_for_xlsx = job_dir / "word_trans.docx"
                translate_docx_inplace(working_src, source_for_xlsx, translator, font_name, on_status)
            if on_status:
                on_status("📊 Converting Word content to Excel (.xlsx)...")
            _docx_to_xlsx(source_for_xlsx, final_output, font_name)
            output_paths = [final_output]

    # ------------------------------------------------------------------
    # Source: Excel (.xlsx)
    # ------------------------------------------------------------------
    elif src_ext == ".xlsx":
        if target_format == "xlsx":
            if do_translate:
                assert translator is not None
                translate_xlsx_inplace(working_src, final_output, translator, font_name, on_status)
            else:
                shutil.copy2(working_src, final_output)
            output_paths = [final_output]

        elif target_format in ("pdf", "jpg"):
            source_for_pdf = job_dir / "excel_prep.xlsx"
            translate_xlsx_inplace(
                working_src,
                source_for_pdf,
                translator if do_translate else None,
                font_name,
                on_status,
            )
            _prepare_excel_for_pdf(source_for_pdf)
            if on_status:
                on_status("🖨️ Exporting Excel workbook to PDF...")
            rendered = libreoffice_convert(source_for_pdf, job_dir / "pdf_out", "pdf")
            output_pages = _pdf_page_count(rendered)
            source_pages = output_pages
            if target_format == "pdf":
                shutil.move(str(rendered), str(final_output))
                output_paths = [final_output]
            else:
                if on_status:
                    on_status("🖼️ Exporting Excel sheets as JPG image(s)...")
                output_paths = _pdf_to_jpg_pages(
                    rendered, job_dir / "jpg_out", original_filename, target_lang
                )
                output_pages = len(output_paths)

        elif target_format == "docx":
            source_for_docx = working_src
            if do_translate:
                assert translator is not None
                source_for_docx = job_dir / "excel_trans.xlsx"
                translate_xlsx_inplace(working_src, source_for_docx, translator, font_name, on_status)
            if on_status:
                on_status("📝 Rendering Excel sheets to Word (.docx)...")
            _xlsx_to_docx(source_for_docx, final_output, font_name)
            output_paths = [final_output]

    else:
        raise ConversionError(
            f"Unsupported input file type '{src_ext}'. "
            "Supported types: PDF (.pdf), Word (.docx, .doc), Excel (.xlsx, .xls), Images (.jpg/.png/.webp/.bmp/.tiff)."
        )

    if translator and translator.failed_count > 0:
        warnings.append(
            f"{translator.failed_count} text segment(s) could not be translated and were kept in the original language."
        )

    return ConversionResult(
        output_path=output_paths[0],
        output_paths=output_paths,
        source_format=src_ext.lstrip(".").upper(),
        target_format=target_format,
        target_lang=target_lang,
        source_pages=source_pages,
        output_pages=output_pages,
        translated_segments=translator.translated_count if translator else 0,
        failed_segments=translator.failed_count if translator else 0,
        translation_backend=translator.backend_used if translator else None,
        warnings=warnings,
    )

