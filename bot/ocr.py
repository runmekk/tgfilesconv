from __future__ import annotations

import base64
import json
import logging
import mimetypes
import re
import urllib.error
import urllib.request
from dataclasses import dataclass, field
from pathlib import Path
from typing import Callable

import cv2
import numpy as np
import pymupdf as fitz
import pytesseract
from PIL import Image, ImageOps

from .config import (
    GEMINI_API_KEY,
    GEMINI_MODEL,
    MAX_OCR_PDF_PAGES,
    OCR_OPTIONS,
    find_tesseract,
    has_gemini_ocr,
)

logger = logging.getLogger(__name__)

ProgressCallback = Callable[[str], None]


@dataclass
class OcrPageResult:
    text: str
    tables: list[list[list[str]]] = field(default_factory=list)
    engine_used: str = "tesseract"
    warnings: list[str] = field(default_factory=list)


def _guess_mime(path: Path) -> str:
    mime, _ = mimetypes.guess_type(str(path))
    if mime and mime.startswith("image/"):
        return mime
    return "image/png"


def _deskew_gray(gray: np.ndarray) -> np.ndarray:
    """Correct small page tilt angles (-12° to +12°) for better OCR accuracy."""
    try:
        inverted = cv2.bitwise_not(gray)
        _, thresh = cv2.threshold(inverted, 0, 255, cv2.THRESH_BINARY | cv2.THRESH_OTSU)
        coords = np.column_stack(np.where(thresh > 0))
        if len(coords) < 200:
            return gray
        angle = cv2.minAreaRect(coords)[-1]
        if angle < -45:
            angle = -(90 + angle)
        elif angle > 45:
            angle = 90 - angle
        else:
            angle = -angle
        if abs(angle) < 0.8 or abs(angle) > 12.0:
            return gray
        h, w = gray.shape[:2]
        center = (w // 2, h // 2)
        matrix = cv2.getRotationMatrix2D(center, angle, 1.0)
        return cv2.warpAffine(
            gray,
            matrix,
            (w, h),
            flags=cv2.INTER_CUBIC,
            borderMode=cv2.BORDER_REPLICATE,
        )
    except Exception as exc:  # noqa: BLE001
        logger.debug("Deskew skipped: %s", exc)
        return gray


def preprocess_image_for_ocr(image_path: Path, handwritten: bool = False) -> np.ndarray:
    """
    Preprocess an image for maximum Tamil + English Tesseract OCR accuracy:
    - EXIF auto-rotation
    - Upscale small images so Tamil vowel signs stay crisp
    - Grayscale + gentle denoising
    - Contrast normalization / adaptive thresholding (for uneven lighting or handwriting)
    - Small-angle deskew
    """
    with Image.open(str(image_path)) as pil_img:
        pil_img = ImageOps.exif_transpose(pil_img)
        rgb = np.array(pil_img.convert("RGB"))

    gray = cv2.cvtColor(rgb, cv2.COLOR_RGB2GRAY)

    h, w = gray.shape[:2]
    min_dim = min(h, w)
    if min_dim < 1000:
        scale = min(3.0, 1400.0 / max(min_dim, 1))
        gray = cv2.resize(gray, None, fx=scale, fy=scale, interpolation=cv2.INTER_CUBIC)
    elif max(h, w) > 3600:
        scale = 3200.0 / max(h, w)
        gray = cv2.resize(gray, None, fx=scale, fy=scale, interpolation=cv2.INTER_AREA)

    # Mild denoise while preserving sharp Tamil edges
    denoised = cv2.bilateralFilter(gray, d=5, sigmaColor=50, sigmaSpace=50)
    deskewed = _deskew_gray(denoised)

    if handwritten:
        # Adaptive threshold handles notebook shadows & ballpoint/gel pen ink contrast
        binary = cv2.adaptiveThreshold(
            deskewed,
            255,
            cv2.ADAPTIVE_THRESH_GAUSSIAN_C,
            cv2.THRESH_BINARY,
            31,
            15,
        )
        # Tiny close operation helps bridge thin handwritten strokes
        kernel = np.ones((2, 2), np.uint8)
        return cv2.morphologyEx(binary, cv2.MORPH_CLOSE, kernel)

    # Printed mode: CLAHE contrast boost + Otsu thresholding
    clahe = cv2.createCLAHE(clipLimit=2.0, tileGridSize=(8, 8))
    enhanced = clahe.apply(deskewed)
    _, otsu = cv2.threshold(enhanced, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)
    return otsu


def _extract_tables_from_text_lines(text: str) -> list[list[list[str]]]:
    """Heuristically detect simple tabular rows (separated by tabs, pipes, or 2+ spaces)."""
    rows: list[list[str]] = []
    for raw_line in text.splitlines():
        line = raw_line.strip()
        if not line:
            continue
        if "|" in line:
            cells = [c.strip() for c in line.strip("|").split("|")]
            if len(cells) >= 2 and any(cells):
                rows.append(cells)
                continue
        if "\t" in line:
            cells = [c.strip() for c in line.split("\t")]
            if len(cells) >= 2 and any(cells):
                rows.append(cells)
                continue
        # Multiple consecutive spaces indicating column alignment
        cells = re.split(r"\s{2,}", line)
        if len(cells) >= 2 and all(len(c) < 60 for c in cells):
            rows.append([c.strip() for c in cells])

    if len(rows) >= 2:
        col_counts = [len(r) for r in rows]
        if max(col_counts) >= 2:
            max_c = max(col_counts)
            normalized = [r + [""] * (max_c - len(r)) for r in rows]
            return [normalized]
    return []


def ocr_with_tesseract(
    image_path: Path,
    tess_lang: str = "tam+eng",
    handwritten: bool = False,
) -> OcrPageResult:
    """Run offline Tesseract OCR (Tamil + English) with OpenCV preprocessing."""
    if not find_tesseract():
        raise RuntimeError(
            "Tesseract OCR is not installed on the server. "
            "Install tesseract-ocr, tesseract-ocr-tam, and tesseract-ocr-eng."
        )

    processed = preprocess_image_for_ocr(image_path, handwritten=handwritten)
    config = "--oem 3 --psm 6" if handwritten else "--oem 3 --psm 3"

    text = pytesseract.image_to_string(processed, lang=tess_lang, config=config)
    text = text.strip()

    # If auto page segmentation yielded almost nothing, retry with uniform block mode
    if len(text) < 10 and not handwritten:
        retry_text = pytesseract.image_to_string(
            processed, lang=tess_lang, config="--oem 3 --psm 6"
        ).strip()
        if len(retry_text) > len(text):
            text = retry_text

    # Also try clean grayscale without binarization if result looks very short
    if len(text) < 8:
        with Image.open(str(image_path)) as pil_img:
            pil_img = ImageOps.exif_transpose(pil_img).convert("L")
            gray_text = pytesseract.image_to_string(
                pil_img, lang=tess_lang, config="--oem 3 --psm 6"
            ).strip()
            if len(gray_text) > len(text):
                text = gray_text

    warnings: list[str] = []
    if handwritten and not has_gemini_ocr():
        warnings.append(
            "Handwritten OCR used offline Tesseract fallback. "
            "For much higher accuracy on cursive Tamil/English handwriting, "
            "add a free `GEMINI_API_KEY` in `.env`."
        )
    if not text:
        warnings.append("No readable text was detected in this image.")

    tables = _extract_tables_from_text_lines(text)
    return OcrPageResult(
        text=text,
        tables=tables,
        engine_used=f"tesseract ({tess_lang})",
        warnings=warnings,
    )


def _strip_json_fences(raw: str) -> str:
    cleaned = raw.strip()
    if cleaned.startswith("```"):
        cleaned = re.sub(r"^```(?:json)?\s*", "", cleaned, flags=re.IGNORECASE)
        cleaned = re.sub(r"\s*```$", "", cleaned)
    return cleaned.strip()


def ocr_with_gemini(
    image_path: Path,
    tess_lang: str = "tam+eng",
    handwritten: bool = True,
) -> OcrPageResult:
    """
    Use Gemini Vision REST API for high-accuracy Tamil & English OCR
    (excellent for handwritten notes, mixed scripts, curved paper, and complex tables).
    """
    if not has_gemini_ocr():
        raise RuntimeError("GEMINI_API_KEY is not configured.")

    lang_desc_map = {
        "tam+eng": "Tamil (தமிழ்) and English",
        "tam": "Tamil (தமிழ்)",
        "eng": "English",
    }
    lang_desc = lang_desc_map.get(tess_lang, "Tamil and English")
    style_desc = "handwritten" if handwritten else "printed or handwritten"

    prompt = (
        f"Perform accurate OCR on this {style_desc} document image written in {lang_desc}. "
        "Transcribe ALL visible text faithfully in its original language(s) without translating or summarizing. "
        "Preserve Tamil vowel signs, pulli (்), spelling, numbers, dates, and paragraph structure carefully. "
        "If the image contains any tables, bills, receipts, forms, or column-aligned rows, "
        "extract them into the `tables` array as 2D string matrices. "
        "Respond ONLY with valid JSON using this exact schema:\n"
        '{"text": "full transcribed text with line breaks", "tables": [[["col1","col2"],["v1","v2"]]]}\n'
        "If there are no tables, set `tables` to []."
    )

    img_bytes = image_path.read_bytes()
    b64_img = base64.b64encode(img_bytes).decode("ascii")
    mime = _guess_mime(image_path)

    payload = {
        "contents": [
            {
                "parts": [
                    {"text": prompt},
                    {"inline_data": {"mime_type": mime, "data": b64_img}},
                ]
            }
        ],
        "generationConfig": {
            "temperature": 0.0,
            "responseMimeType": "application/json",
        },
    }

    url = (
        f"https://generativelanguage.googleapis.com/v1beta/models/"
        f"{GEMINI_MODEL}:generateContent"
    )
    req = urllib.request.Request(
        url,
        data=json.dumps(payload).encode("utf-8"),
        headers={
            "Content-Type": "application/json",
            "x-goog-api-key": GEMINI_API_KEY,
        },
        method="POST",
    )
    try:
        with urllib.request.urlopen(req, timeout=60) as resp:
            data = json.loads(resp.read().decode("utf-8"))
    except urllib.error.HTTPError as exc:
        detail = ""
        try:
            err_body = json.loads(exc.read().decode("utf-8", errors="ignore"))
            detail = str(err_body.get("error", {}).get("message") or "").strip()
        except Exception:  # noqa: BLE001
            detail = ""
        if detail:
            raise RuntimeError(f"HTTP {exc.code}: {detail[:220]}") from exc
        raise RuntimeError(f"HTTP {exc.code}: {exc.reason}") from exc

    candidates = data.get("candidates") or []
    if not candidates:
        raise RuntimeError("Gemini returned no candidates.")
    parts = candidates[0].get("content", {}).get("parts") or []
    raw_text = "".join(p.get("text", "") for p in parts if isinstance(p, dict)).strip()
    if not raw_text:
        raise RuntimeError("Gemini returned empty OCR text.")

    tables: list[list[list[str]]] = []
    text = raw_text
    try:
        parsed = json.loads(_strip_json_fences(raw_text))
        if isinstance(parsed, dict):
            text = str(parsed.get("text") or "").strip()
            raw_tables = parsed.get("tables") or []
            if isinstance(raw_tables, list):
                for tbl in raw_tables:
                    if isinstance(tbl, list) and tbl:
                        norm_tbl = [
                            ["" if c is None else str(c).strip() for c in row]
                            for row in tbl
                            if isinstance(row, list) and any(str(c or "").strip() for c in row)
                        ]
                        if norm_tbl:
                            max_cols = max(len(r) for r in norm_tbl)
                            tables.append([r + [""] * (max_cols - len(r)) for r in norm_tbl])
    except json.JSONDecodeError:
        logger.warning("Gemini OCR returned non-JSON; using raw text output.")
        tables = _extract_tables_from_text_lines(text)

    if not text and tables:
        text = "\n".join("\t".join(r) for tbl in tables for r in tbl)

    return OcrPageResult(
        text=text,
        tables=tables,
        engine_used=f"Gemini Vision ({GEMINI_MODEL})",
        warnings=[] if text else ["No readable text was detected in this image."],
    )


def ocr_image_file(image_path: Path, ocr_mode: str = "pr_tam_eng") -> OcrPageResult:
    """
    Run OCR on a single image file using the best available engine:
    - If handwritten mode & GEMINI_API_KEY is configured -> Gemini Vision (high accuracy)
    - If printed mode & GEMINI_API_KEY is configured -> Gemini Vision (great tables & mixed Tamil/English),
      falling back cleanly to offline Tesseract on any API error
    - Otherwise -> offline Tesseract OCR with OpenCV preprocessing
    """
    opt = OCR_OPTIONS.get(ocr_mode, OCR_OPTIONS["pr_tam_eng"])

    if has_gemini_ocr():
        try:
            return ocr_with_gemini(
                image_path=image_path,
                tess_lang=opt.tess_lang,
                handwritten=opt.handwritten,
            )
        except Exception as exc:  # noqa: BLE001
            logger.warning("Gemini OCR failed (%s); falling back to Tesseract.", exc)
            fallback = ocr_with_tesseract(
                image_path=image_path,
                tess_lang=opt.tess_lang,
                handwritten=opt.handwritten,
            )
            fallback.warnings.insert(
                0, f"Gemini Vision OCR failed ({exc}); used offline Tesseract fallback."
            )
            return fallback

    return ocr_with_tesseract(
        image_path=image_path,
        tess_lang=opt.tess_lang,
        handwritten=opt.handwritten,
    )


def ocr_pdf_pages(
    pdf_path: Path,
    temp_dir: Path,
    ocr_mode: str = "pr_tam_eng",
    on_status: ProgressCallback | None = None,
) -> list[OcrPageResult]:
    """Render each page of a scanned/image-only PDF at 250 DPI and run OCR page by page."""
    temp_dir.mkdir(parents=True, exist_ok=True)
    results: list[OcrPageResult] = []

    with fitz.open(str(pdf_path)) as pdf:
        total_pages = len(pdf)
        pages_to_process = min(total_pages, MAX_OCR_PDF_PAGES)
        truncated_warning = (
            f"PDF has {total_pages} pages; OCR processed the first {pages_to_process} pages."
            if total_pages > MAX_OCR_PDF_PAGES
            else None
        )

        for idx in range(pages_to_process):
            if on_status:
                on_status(f"🔎 OCR reading page {idx + 1}/{pages_to_process}...")
            page = pdf[idx]
            pix = page.get_pixmap(dpi=250, colorspace=fitz.csRGB)
            img_path = temp_dir / f"pdf_page_{idx + 1}.png"
            pix.save(str(img_path))
            res = ocr_image_file(img_path, ocr_mode=ocr_mode)
            if idx == 0 and truncated_warning:
                res.warnings.append(truncated_warning)
            results.append(res)

    return results
