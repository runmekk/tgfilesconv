from __future__ import annotations

import re
import shutil
import sys
from pathlib import Path

import openpyxl
import pymupdf as fitz
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from bot.converters import convert_and_translate, libreoffice_convert

TAMIL_RE = re.compile(r"[\u0B80-\u0BFF]")


def _set_font_cs(run, font_name: str) -> None:
    run.font.name = font_name
    r_pr = run._r.get_or_add_rPr()
    r_fonts = r_pr.find(qn("w:rFonts"))
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        r_pr.insert(0, r_fonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        r_fonts.set(qn(attr), font_name)


def make_bilingual_image_and_scanned_pdf(samples_dir: Path) -> tuple[Path, Path, Path]:
    """
    Create realistic printed images & a scanned (image-only) PDF using LibreOffice HarfBuzz
    so Tamil ligatures are shaped properly before OCR testing.
    """
    # 1. Mixed Tamil + English document
    doc = Document()
    for text in (
        "வணக்கம் தமிழ்நாடு",
        "Welcome to Chennai Office",
        "மாதாந்திர விற்பனை அறிக்கை 2026",
        "Monthly Sales Summary Report",
    ):
        p = doc.add_paragraph()
        r = p.add_run(text)
        r.font.size = fitz.paper_size("a4")[0] and None
        from docx.shared import Pt
        r.font.size = Pt(18)
        _set_font_cs(r, "Noto Sans Tamil")
    docx_bi = samples_dir / "bilingual.docx"
    doc.save(str(docx_bi))
    pdf_bi = libreoffice_convert(docx_bi, samples_dir, "pdf")
    img_bi = samples_dir / "bilingual_tam_eng.png"
    with fitz.open(str(pdf_bi)) as pdf:
        pix = pdf[0].get_pixmap(dpi=250, colorspace=fitz.csRGB)
        pix.save(str(img_bi))

    # Build image-only (scanned) PDF containing zero selectable text
    scanned_pdf = samples_dir / "scanned_tam_eng.pdf"
    with fitz.open() as new_pdf:
        with fitz.open(str(img_bi)) as img_doc:
            rect = img_doc[0].rect
        page = new_pdf.new_page(width=rect.width, height=rect.height)
        page.insert_image(rect, filename=str(img_bi))
        new_pdf.save(str(scanned_pdf))

    # 2. English-only image (for OCR -> Translate to Tamil test)
    doc_en = Document()
    from docx.shared import Pt
    for text in (
        "Customer Invoice Summary",
        "Thank you for shopping with us.",
        "Delivery status is completed.",
    ):
        p = doc_en.add_paragraph()
        r = p.add_run(text)
        r.font.size = Pt(18)
    docx_en = samples_dir / "english_note.docx"
    doc_en.save(str(docx_en))
    pdf_en = libreoffice_convert(docx_en, samples_dir, "pdf")
    img_en = samples_dir / "english_note.png"
    with fitz.open(str(pdf_en)) as pdf:
        pix = pdf[0].get_pixmap(dpi=250, colorspace=fitz.csRGB)
        pix.save(str(img_en))

    return img_bi, img_en, scanned_pdf


def read_output_text(path: Path) -> str:
    ext = path.suffix.lower()
    if ext == ".docx":
        d = Document(str(path))
        parts = [p.text for p in d.paragraphs if p.text.strip()]
        for t in d.tables:
            for row in t.rows:
                for cell in row.cells:
                    if cell.text.strip():
                        parts.append(cell.text.strip())
        return "\n".join(parts)
    if ext == ".pdf":
        with fitz.open(str(path)) as pdf:
            return "\n".join(p.get_text("text") for p in pdf)
    if ext == ".xlsx":
        wb = openpyxl.load_workbook(str(path), data_only=True)
        parts = []
        for ws in wb.worksheets:
            for row in ws.iter_rows(values_only=True):
                for v in row:
                    if v is not None:
                        parts.append(str(v))
        return "\n".join(parts)
    return ""


def main() -> None:
    out_root = ROOT / "tests" / "ocr_output"
    if out_root.exists():
        shutil.rmtree(out_root)
    samples = out_root / "samples"
    work = out_root / "work"
    samples.mkdir(parents=True, exist_ok=True)
    work.mkdir(parents=True, exist_ok=True)

    img_bi, img_en, scanned_pdf = make_bilingual_image_and_scanned_pdf(samples)
    print(f"Created OCR samples: {img_bi.name}, {img_en.name}, {scanned_pdf.name}")

    # Confirm scanned_pdf truly has 0 selectable text
    with fitz.open(str(scanned_pdf)) as pdf:
        assert len(pdf[0].get_text("text").strip()) == 0
    print("Verified scanned PDF has 0 selectable text chars.")

    cases = [
        (img_bi, "docx", "none", "pr_tam_eng", "Tamil+English Image -> Word"),
        (img_bi, "pdf", "none", "pr_tam_eng", "Tamil+English Image -> PDF"),
        (img_bi, "xlsx", "none", "pr_tam_eng", "Tamil+English Image -> Excel"),
        (img_bi, "docx", "none", "hw_tam_eng", "Handwritten mode fallback -> Word"),
        (img_en, "docx", "ta", "pr_eng", "English Image -> OCR -> Tamil Word"),
        (scanned_pdf, "docx", "none", "pr_tam_eng", "Scanned Tamil+Eng PDF -> Word"),
    ]

    print("\n=== OCR Pipeline Tests ===")
    for src, fmt, lang, mode, label in cases:
        res = convert_and_translate(
            input_path=src,
            original_filename=src.name,
            target_format=fmt,
            target_lang=lang,
            work_dir=work,
            ocr_mode=mode,
        )
        assert res.output_path.is_file() and res.output_path.stat().st_size > 0
        txt = read_output_text(res.output_path)
        has_tamil = bool(TAMIL_RE.search(txt))
        print(
            f"PASS: {label} | engine={res.ocr_engine} | "
            f"has_tamil={has_tamil} | size={res.output_path.stat().st_size:,}B"
        )
        if mode == "hw_tam_eng":
            assert any("GEMINI_API_KEY" in w for w in res.warnings), (
                f"Expected Gemini hint warning, got: {res.warnings}"
            )
            print("  PASS: Handwritten fallback warning shown cleanly.")
        if lang == "ta" or src in (img_bi, scanned_pdf):
            assert has_tamil, f"Expected Tamil text in output for {label}, got:\n{txt}"
        preview = " | ".join(line.strip() for line in txt.splitlines() if line.strip())
        print(f"  OCR/Output text: {preview[:140]}")

    print("\nALL OCR TESTS PASSED.")


if __name__ == "__main__":
    main()
