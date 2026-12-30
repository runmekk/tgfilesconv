from __future__ import annotations

import re
import shutil
import sys
from pathlib import Path

import pymupdf as fitz
import openpyxl
from docx import Document

ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from bot.converters import build_output_filename, convert_and_translate, libreoffice_convert
from bot.translator import _split_long_text, should_translate

TAMIL_RE = re.compile(r"[\u0B80-\u0BFF]")


def make_sample_docx(path: Path) -> Path:
    doc = Document()
    doc.add_heading("Monthly Sales Report", level=1)
    doc.add_paragraph(
        "Welcome to the monthly summary. This report explains our product sales and customer feedback."
    )
    table = doc.add_table(rows=4, cols=3)
    table.style = "Table Grid"
    headers = ["Product Name", "Quantity", "Status"]
    for i, h in enumerate(headers):
        table.rows[0].cells[i].text = h
    rows = [
        ["Wireless Mouse", "25", "Delivered"],
        ["Mechanical Keyboard", "14", "In Transit"],
        ["Laptop Stand", "40", "Completed"],
    ]
    for r_idx, row in enumerate(rows, start=1):
        for c_idx, val in enumerate(row):
            table.rows[r_idx].cells[c_idx].text = val
    doc.save(str(path))
    return path


def make_sample_xlsx(path: Path) -> Path:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Expenses"
    ws.append(["Category", "Description", "Amount"])
    ws.append(["Travel", "Bus ticket to Chennai", 850])
    ws.append(["Food", "Team lunch meeting", 1450])
    ws.append(["Office", "Printer paper bundle", 600])
    ws.append(["Total", "Monthly total expense", "=SUM(C2:C4)"])
    wb.save(str(path))
    return path


def extract_docx_text(path: Path) -> str:
    doc = Document(str(path))
    parts = [p.text for p in doc.paragraphs if p.text.strip()]
    for t in doc.tables:
        for row in t.rows:
            for cell in row.cells:
                if cell.text.strip():
                    parts.append(cell.text.strip())
    return "\n".join(parts)


def extract_pdf_text(path: Path) -> str:
    with fitz.open(str(path)) as pdf:
        return "\n".join(page.get_text("text") for page in pdf)


def extract_xlsx_text(path: Path) -> str:
    wb = openpyxl.load_workbook(str(path), data_only=False)
    parts: list[str] = []
    for ws in wb.worksheets:
        for row in ws.iter_rows(values_only=True):
            for v in row:
                if v is not None:
                    parts.append(str(v))
    return "\n".join(parts)


def run_unit_tests() -> None:
    print("=== Unit Tests ===")
    assert should_translate("Hello world") is True
    assert should_translate("12345") is False
    assert should_translate("₹1,250.50") is False
    assert should_translate("=SUM(A1:A10)") is False
    assert should_translate("https://example.com") is False
    assert should_translate("test@example.com") is False
    assert should_translate("   ") is False
    assert should_translate("2026-12-30") is False

    assert build_output_filename("Report Q1.pdf", "docx", "ta") == "Report Q1_ta.docx"
    assert build_output_filename("Report Q1.xlsx", "pdf", "none") == "Report Q1_converted.pdf"

    chunks = _split_long_text("Hello world. " * 400, max_chars=500)
    assert len(chunks) > 1 and all(len(c) <= 500 for c in chunks)
    print("PASS: unit tests")


def run_integration_tests() -> None:
    out_root = ROOT / "tests" / "output"
    if out_root.exists():
        shutil.rmtree(out_root)
    samples_dir = out_root / "samples"
    work_dir = out_root / "work"
    samples_dir.mkdir(parents=True, exist_ok=True)
    work_dir.mkdir(parents=True, exist_ok=True)

    sample_docx = make_sample_docx(samples_dir / "english_report.docx")
    sample_xlsx = make_sample_xlsx(samples_dir / "english_expenses.xlsx")
    sample_pdf = libreoffice_convert(sample_docx, samples_dir, "pdf")
    print(f"Created samples: {sample_docx.name}, {sample_xlsx.name}, {sample_pdf.name}")

    # Test all 9 format conversion pairs (convert-only first)
    pairs = [
        (sample_pdf, "pdf"),
        (sample_pdf, "docx"),
        (sample_pdf, "xlsx"),
        (sample_docx, "pdf"),
        (sample_docx, "docx"),
        (sample_docx, "xlsx"),
        (sample_xlsx, "pdf"),
        (sample_xlsx, "docx"),
        (sample_xlsx, "xlsx"),
    ]
    print("\n=== Conversion-Only Matrix (9/9) ===")
    for src, target in pairs:
        res = convert_and_translate(
            input_path=src,
            original_filename=src.name,
            target_format=target,
            target_lang="none",
            work_dir=work_dir,
        )
        assert res.output_path.is_file() and res.output_path.stat().st_size > 0
        print(f"PASS: {src.suffix} -> .{target} ({res.output_path.stat().st_size:,} bytes)")

    # Test English -> Tamil translation across PDF, Word, Excel
    print("\n=== English -> Tamil Translation Tests ===")
    trans_cases = [
        (sample_pdf, "docx", "English PDF -> Tamil Word"),
        (sample_pdf, "pdf", "English PDF -> Tamil PDF"),
        (sample_pdf, "xlsx", "English PDF -> Tamil Excel"),
        (sample_xlsx, "xlsx", "English Excel -> Tamil Excel"),
        (sample_xlsx, "pdf", "English Excel -> Tamil PDF"),
        (sample_docx, "docx", "English Word -> Tamil Word"),
    ]
    for src, target, label in trans_cases:
        res = convert_and_translate(
            input_path=src,
            original_filename=src.name,
            target_format=target,
            target_lang="ta",
            work_dir=work_dir,
        )
        assert res.output_path.is_file() and res.output_path.stat().st_size > 0
        if target == "docx":
            text = extract_docx_text(res.output_path)
        elif target == "pdf":
            text = extract_pdf_text(res.output_path)
        else:
            text = extract_xlsx_text(res.output_path)

        has_tamil = bool(TAMIL_RE.search(text))
        print(
            f"{'PASS' if has_tamil else 'WARN'}: {label} | "
            f"segments={res.translated_segments}, failed={res.failed_segments}, "
            f"has_tamil={has_tamil}, size={res.output_path.stat().st_size:,}B"
        )
        if res.warnings:
            print(f"  warnings: {res.warnings}")
        if target == "xlsx" and src == sample_xlsx:
            wb = openpyxl.load_workbook(str(res.output_path), data_only=False)
            formula_val = wb["Expenses"]["C5"].value
            print(f"  Excel formula check C5: {formula_val}")
            assert formula_val == "=SUM(C2:C4)", f"Formula was corrupted: {formula_val}"
            print("  PASS: Excel formula preserved!")
        if has_tamil:
            snippet = next((line.strip() for line in text.splitlines() if TAMIL_RE.search(line)), "")
            print(f"  sample Tamil: {snippet[:90]}")


if __name__ == "__main__":
    run_unit_tests()
    run_integration_tests()
    print("\nALL TESTS COMPLETED.")
