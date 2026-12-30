from __future__ import annotations

import json
import re
import shutil
import sys
from pathlib import Path
from unittest.mock import MagicMock, patch

import openpyxl
import pymupdf as fitz
from docx import Document
from docx.shared import Pt
from PIL import Image

ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from bot import translator as tr_mod
from bot.converters import _pdf_page_count, convert_and_translate, libreoffice_convert

TAMIL_RE = re.compile(r"[\u0B80-\u0BFF]")


def make_3page_english_docx(path: Path) -> Path:
    doc = Document()
    for page_num in range(1, 4):
        if page_num > 1:
            doc.add_page_break()
        doc.add_heading(f"Chapter {page_num}: Business Performance Summary", level=1)
        for j in range(1, 5):
            p = doc.add_paragraph(
                f"Section {page_num}.{j}: Our team achieved strong customer satisfaction, "
                "faster delivery schedules, and consistent product quality across all regions "
                "during this reporting period."
            )
            for run in p.runs:
                run.font.size = Pt(12)
        tbl = doc.add_table(rows=3, cols=3)
        tbl.style = "Table Grid"
        headers = ["Metric", "Target", "Actual"]
        for c, h in enumerate(headers):
            tbl.rows[0].cells[c].text = h
        tbl.rows[1].cells[0].text = "Customer Orders"
        tbl.rows[1].cells[1].text = "120"
        tbl.rows[1].cells[2].text = "138"
        tbl.rows[2].cells[0].text = "On-Time Delivery"
        tbl.rows[2].cells[1].text = "95%"
        tbl.rows[2].cells[2].text = "98%"
    doc.save(str(path))
    return path


def make_2page_scanned_pdf(samples_dir: Path) -> Path:
    doc = Document()
    for page_num in range(1, 3):
        if page_num > 1:
            doc.add_page_break()
        p = doc.add_paragraph(f"Scanned Page {page_num}")
        p.runs[0].font.size = Pt(20)
        p2 = doc.add_paragraph("Welcome to the office report. Thank you for reading.")
        p2.runs[0].font.size = Pt(16)
    d_path = samples_dir / "src_2p.docx"
    doc.save(str(d_path))
    p_path = libreoffice_convert(d_path, samples_dir, "pdf")

    scanned_path = samples_dir / "scanned_2pages.pdf"
    with fitz.open(str(p_path)) as src_pdf, fitz.open() as dst_pdf:
        for i, page in enumerate(src_pdf):
            pix = page.get_pixmap(dpi=200, colorspace=fitz.csRGB)
            img_p = samples_dir / f"scan_p{i+1}.png"
            pix.save(str(img_p))
            new_page = dst_pdf.new_page(width=page.rect.width, height=page.rect.height)
            new_page.insert_image(page.rect, filename=str(img_p))
        dst_pdf.save(str(scanned_path))
    return scanned_path


def make_sample_excel(path: Path) -> Path:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sales"
    ws.append(["Product", "Region", "Amount"])
    ws.append(["Laptop", "Chennai", 55000])
    ws.append(["Keyboard", "Madurai", 1800])
    ws.append(["Total", "All Regions", "=SUM(C2:C3)"])
    wb.save(str(path))
    return path


def test_gemini_batch_parser_mock() -> None:
    print("=== Gemini Free API Batch Translator Mock Test ===")
    fake_json_body = json.dumps(
        {
            "candidates": [
                {
                    "content": {
                        "parts": [
                            {
                                "text": json.dumps(
                                    {
                                        "translations": [
                                            "மாதாந்திர விற்பனை அறிக்கை",
                                            "நன்றி",
                                        ]
                                    },
                                    ensure_ascii=False,
                                )
                            }
                        ]
                    }
                }
            ]
        }
    ).encode("utf-8")

    mock_resp = MagicMock()
    mock_resp.read.return_value = fake_json_body
    mock_resp.__enter__.return_value = mock_resp

    with patch.object(tr_mod, "has_gemini_ocr", return_value=True), \
         patch.object(tr_mod, "GEMINI_API_KEY", "fake-key"), \
         patch("urllib.request.urlopen", return_value=mock_resp):
        out = tr_mod._translate_batch_via_gemini(["Monthly Sales Report", "Thank you"], "ta")
        assert out == ["மாதாந்திர விற்பனை அறிக்கை", "நன்றி"], out
    print("PASS: Gemini JSON batch parser works cleanly!")


def main() -> None:
    test_gemini_batch_parser_mock()

    out_root = ROOT / "tests" / "pages_jpg_output"
    if out_root.exists():
        shutil.rmtree(out_root)
    samples = out_root / "samples"
    work = out_root / "work"
    samples.mkdir(parents=True, exist_ok=True)
    work.mkdir(parents=True, exist_ok=True)

    docx_3p = make_3page_english_docx(samples / "report_3pages.docx")
    pdf_3p = libreoffice_convert(docx_3p, samples, "pdf")
    assert _pdf_page_count(pdf_3p) == 3, f"Expected 3 sample pages, got {_pdf_page_count(pdf_3p)}"
    xlsx_1s = make_sample_excel(samples / "sales.xlsx")
    scanned_2p = make_2page_scanned_pdf(samples)
    assert _pdf_page_count(scanned_2p) == 2

    print("\n=== Exact Page Count & JPG Output Tests ===")

    # 1. 3-page English PDF -> 3-page Tamil PDF
    r1 = convert_and_translate(pdf_3p, pdf_3p.name, "pdf", "ta", work)
    actual_p1 = _pdf_page_count(r1.output_path)
    assert r1.source_pages == 3 and actual_p1 == 3, f"3p PDF->Tamil PDF mismatch: {r1.source_pages} -> {actual_p1}"
    with fitz.open(str(r1.output_path)) as p:
        p1_txt = p[0].get_text("text")
        assert TAMIL_RE.search(p1_txt)
        assert "ஆர்டர்கள்" in p1_txt and "டெலிவரி" in p1_txt, (
            f"Wrapped Tamil table text was clipped! Page 1 text:\n{p1_txt}"
        )
    print(f"PASS: 3p English PDF -> Tamil PDF | pages={r1.source_pages}->{actual_p1} | backend={r1.translation_backend} (no clipping!)")

    # 2. 3-page English PDF -> 3 Tamil JPGs
    r2 = convert_and_translate(pdf_3p, pdf_3p.name, "jpg", "ta", work)
    assert len(r2.output_paths) == 3 and r2.source_pages == 3 and r2.output_pages == 3
    for jp in r2.output_paths:
        with Image.open(str(jp)) as im:
            assert im.format == "JPEG" and im.size[0] > 500
    print(f"PASS: 3p English PDF -> Tamil JPGs | files={[p.name for p in r2.output_paths]}")

    # 3. 3-page English PDF -> 3-page Tamil Word
    r3 = convert_and_translate(pdf_3p, pdf_3p.name, "docx", "ta", work)
    assert r3.source_pages == 3 and r3.output_pages == 3, f"3p PDF->Tamil DOCX mismatch: {r3.source_pages} -> {r3.output_pages}"
    print(f"PASS: 3p English PDF -> Tamil Word | pages={r3.source_pages}->{r3.output_pages}")

    # 4. 3-page English Word -> 3 Tamil JPGs (no translate)
    r4 = convert_and_translate(docx_3p, docx_3p.name, "jpg", "none", work)
    assert len(r4.output_paths) == 3 and r4.source_pages == 3
    print(f"PASS: 3p Word -> JPGs | pages={r4.source_pages}->{len(r4.output_paths)}")

    # 5. 1-sheet English Excel -> 1 Tamil JPG
    r5 = convert_and_translate(xlsx_1s, xlsx_1s.name, "jpg", "ta", work)
    assert len(r5.output_paths) == 1
    with Image.open(str(r5.output_paths[0])) as im:
        assert im.format == "JPEG"
    print(f"PASS: Excel -> Tamil JPG | file={r5.output_paths[0].name} | size={r5.output_paths[0].stat().st_size:,}B")

    # 6. 2-page Scanned PDF -> OCR -> 2-page PDF & 2 JPGs
    r6 = convert_and_translate(scanned_2p, scanned_2p.name, "jpg", "none", work, ocr_mode="pr_eng")
    assert r6.source_pages == 2 and len(r6.output_paths) == 2, f"2p Scanned PDF->JPG mismatch: {r6.source_pages}->{len(r6.output_paths)}"
    print(f"PASS: 2p Scanned PDF (OCR) -> JPGs | pages={r6.source_pages}->{len(r6.output_paths)}")

    # 7. Single image (OCR) -> 1 Tamil JPG
    img_1p = samples / "scan_p1.png"
    r7 = convert_and_translate(img_1p, img_1p.name, "jpg", "ta", work, ocr_mode="pr_eng")
    assert r7.source_pages == 1 and len(r7.output_paths) == 1
    print(f"PASS: 1p Image (OCR) -> Tamil JPG | pages={r7.source_pages}->{len(r7.output_paths)}")

    print("\nALL PAGE-COUNT & JPG TESTS PASSED.")


if __name__ == "__main__":
    main()
