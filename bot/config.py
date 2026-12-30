from __future__ import annotations

import os
import shutil
from dataclasses import dataclass
from pathlib import Path
from dotenv import load_dotenv

load_dotenv()


@dataclass(frozen=True)
class LanguageOption:
    code: str
    label: str
    english_name: str
    font_name: str


@dataclass(frozen=True)
class FormatOption:
    key: str
    ext: str
    label: str
    short_name: str
    mime_type: str


@dataclass(frozen=True)
class OcrOption:
    key: str
    label: str
    tess_lang: str
    handwritten: bool
    description: str


BOT_TOKEN: str = os.getenv("TELEGRAM_BOT_TOKEN", "").strip().strip('"').strip("'")
MAX_FILE_SIZE_MB: int = int(os.getenv("MAX_FILE_SIZE_MB", "20"))
MAX_FILE_SIZE_BYTES: int = MAX_FILE_SIZE_MB * 1024 * 1024
TEMP_DIR: Path = Path(os.getenv("TEMP_DIR", "./tmp_work")).resolve()
CONVERSION_TIMEOUT_SEC: int = int(os.getenv("CONVERSION_TIMEOUT_SEC", "240"))

# OCR settings
GEMINI_API_KEY: str = os.getenv("GEMINI_API_KEY", "").strip().strip('"').strip("'")
GEMINI_MODEL: str = os.getenv("GEMINI_MODEL", "gemini-2.5-flash").strip().strip('"').strip("'") or "gemini-2.5-flash"
MAX_OCR_PDF_PAGES: int = int(os.getenv("MAX_OCR_PDF_PAGES", "20"))

IMAGE_INPUT_EXTS: dict[str, str] = {
    ".jpg": "Image (JPEG)",
    ".jpeg": "Image (JPEG)",
    ".png": "Image (PNG)",
    ".webp": "Image (WEBP)",
    ".bmp": "Image (BMP)",
    ".tif": "Image (TIFF)",
    ".tiff": "Image (TIFF)",
}

DOC_INPUT_EXTS: dict[str, str] = {
    ".pdf": "PDF",
    ".docx": "Word",
    ".doc": "Word (legacy)",
    ".xlsx": "Excel",
    ".xls": "Excel (legacy)",
}

SUPPORTED_INPUT_EXTS: dict[str, str] = {**DOC_INPUT_EXTS, **IMAGE_INPUT_EXTS}

OCR_OPTIONS: dict[str, OcrOption] = {
    "pr_tam_eng": OcrOption(
        key="pr_tam_eng",
        label="🖨️ Printed: தமிழ் + English",
        tess_lang="tam+eng",
        handwritten=False,
        description="Printed Tamil & English",
    ),
    "hw_tam_eng": OcrOption(
        key="hw_tam_eng",
        label="✍️ Handwritten: தமிழ் + English",
        tess_lang="tam+eng",
        handwritten=True,
        description="Handwritten Tamil & English",
    ),
    "pr_tam": OcrOption(
        key="pr_tam",
        label="🖨️ தமிழ் மட்டும் (Tamil Only)",
        tess_lang="tam",
        handwritten=False,
        description="Printed Tamil",
    ),
    "hw_tam": OcrOption(
        key="hw_tam",
        label="✍️ Handwritten: தமிழ்",
        tess_lang="tam",
        handwritten=True,
        description="Handwritten Tamil",
    ),
    "pr_eng": OcrOption(
        key="pr_eng",
        label="🖨️ English Only",
        tess_lang="eng",
        handwritten=False,
        description="Printed English",
    ),
    "hw_eng": OcrOption(
        key="hw_eng",
        label="✍️ Handwritten: English",
        tess_lang="eng",
        handwritten=True,
        description="Handwritten English",
    ),
}

OUTPUT_FORMATS: dict[str, FormatOption] = {
    "pdf": FormatOption(
        key="pdf",
        ext=".pdf",
        label="📄 PDF (.pdf)",
        short_name="PDF",
        mime_type="application/pdf",
    ),
    "docx": FormatOption(
        key="docx",
        ext=".docx",
        label="📝 Word (.docx)",
        short_name="Word",
        mime_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    ),
    "xlsx": FormatOption(
        key="xlsx",
        ext=".xlsx",
        label="📊 Excel (.xlsx)",
        short_name="Excel",
        mime_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    ),
    "jpg": FormatOption(
        key="jpg",
        ext=".jpg",
        label="🖼️ JPG (.jpg)",
        short_name="JPG",
        mime_type="image/jpeg",
    ),
}

# Primary quick-select languages (shown on page 1)
PRIMARY_LANGUAGE_CODES: list[str] = [
    "none",
    "ta",
    "en",
    "hi",
    "te",
    "ml",
    "kn",
    "es",
    "fr",
    "de",
    "ar",
]

# Extra languages (shown on page 2 / "More")
MORE_LANGUAGE_CODES: list[str] = [
    "bn",
    "gu",
    "mr",
    "pa",
    "ur",
    "si",
    "zh-CN",
    "ja",
    "ko",
    "ru",
    "pt",
    "it",
]

LANGUAGES: dict[str, LanguageOption] = {
    "none": LanguageOption("none", "🔄 No Translate (Keep Original)", "Original", "Noto Sans Tamil"),
    "ta": LanguageOption("ta", "🇮🇳 தமிழ் (Tamil)", "Tamil", "Noto Sans Tamil"),
    "en": LanguageOption("en", "🇬🇧 English", "English", "Noto Sans"),
    "hi": LanguageOption("hi", "🇮🇳 हिन्दी (Hindi)", "Hindi", "Noto Sans Devanagari"),
    "te": LanguageOption("te", "🇮🇳 తెలుగు (Telugu)", "Telugu", "Noto Sans Telugu"),
    "ml": LanguageOption("ml", "🇮🇳 മലയാളം (Malayalam)", "Malayalam", "Noto Sans Malayalam"),
    "kn": LanguageOption("kn", "🇮🇳 ಕನ್ನಡ (Kannada)", "Kannada", "Noto Sans Kannada"),
    "es": LanguageOption("es", "🇪🇸 Español (Spanish)", "Spanish", "Noto Sans"),
    "fr": LanguageOption("fr", "🇫🇷 Français (French)", "French", "Noto Sans"),
    "de": LanguageOption("de", "🇩🇪 Deutsch (German)", "German", "Noto Sans"),
    "ar": LanguageOption("ar", "🇸🇦 العربية (Arabic)", "Arabic", "Noto Sans Arabic"),
    "bn": LanguageOption("bn", "🇮🇳 বাংলা (Bengali)", "Bengali", "Noto Sans Bengali"),
    "gu": LanguageOption("gu", "🇮🇳 ગુજરાતી (Gujarati)", "Gujarati", "Noto Sans Gujarati"),
    "mr": LanguageOption("mr", "🇮🇳 मराठी (Marathi)", "Marathi", "Noto Sans Devanagari"),
    "pa": LanguageOption("pa", "🇮🇳 ਪੰਜਾਬੀ (Punjabi)", "Punjabi", "Noto Sans Gurmukhi"),
    "ur": LanguageOption("ur", "🇵🇰 اردو (Urdu)", "Urdu", "Noto Sans Arabic"),
    "si": LanguageOption("si", "🇱🇰 සිංහල (Sinhala)", "Sinhala", "Noto Sans Sinhala"),
    "zh-CN": LanguageOption("zh-CN", "🇨🇳 中文 (Chinese)", "Chinese", "Noto Sans CJK SC"),
    "ja": LanguageOption("ja", "🇯🇵 日本語 (Japanese)", "Japanese", "Noto Sans CJK JP"),
    "ko": LanguageOption("ko", "🇰🇷 한국어 (Korean)", "Korean", "Noto Sans CJK KR"),
    "ru": LanguageOption("ru", "🇷🇺 Русский (Russian)", "Russian", "Noto Sans"),
    "pt": LanguageOption("pt", "🇵🇹 Português (Portuguese)", "Portuguese", "Noto Sans"),
    "it": LanguageOption("it", "🇮🇹 Italiano (Italian)", "Italian", "Noto Sans"),
}


def find_libreoffice() -> str | None:
    """Return path to soffice/libreoffice binary if available."""
    configured = os.getenv("LIBREOFFICE_BIN", "").strip()
    if configured and Path(configured).is_file():
        return configured
    for candidate in ("soffice", "libreoffice"):
        found = shutil.which(candidate)
        if found:
            return found
    return None


def find_tesseract() -> str | None:
    """Return path to tesseract binary if available."""
    return shutil.which("tesseract")


def has_gemini_ocr() -> bool:
    """Return True if a Gemini API key is configured for handwriting AI OCR."""
    return bool(GEMINI_API_KEY and GEMINI_API_KEY != "your_gemini_api_key_here")
