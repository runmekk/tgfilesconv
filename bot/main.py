from __future__ import annotations

import asyncio
import logging
import os
import shutil
import threading
import time
import uuid
import zipfile
from dataclasses import dataclass
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

from telegram import InlineKeyboardButton, InlineKeyboardMarkup, Update
from telegram.constants import ChatAction
from telegram.ext import (
    Application,
    CallbackQueryHandler,
    CommandHandler,
    ContextTypes,
    MessageHandler,
    filters,
)

from .config import (
    BOT_TOKEN,
    IMAGE_INPUT_EXTS,
    LANGUAGES,
    MAX_FILE_SIZE_BYTES,
    MAX_FILE_SIZE_MB,
    MORE_LANGUAGE_CODES,
    OCR_OPTIONS,
    OUTPUT_FORMATS,
    PRIMARY_LANGUAGE_CODES,
    SUPPORTED_INPUT_EXTS,
    TEMP_DIR,
    find_libreoffice,
    find_tesseract,
    has_gemini_ocr,
)
from .converters import ConversionError, convert_and_translate

logging.basicConfig(
    format="%(asctime)s | %(levelname)-7s | %(name)s | %(message)s",
    level=logging.INFO,
)
# Prevent python-telegram-bot's HTTP client from printing the bot token URL in logs
logging.getLogger("httpx").setLevel(logging.WARNING)
logging.getLogger("httpcore").setLevel(logging.WARNING)
logger = logging.getLogger(__name__)


@dataclass
class PendingJob:
    job_id: str
    user_id: int
    file_path: Path
    original_filename: str
    file_size_bytes: int
    input_ext: str
    is_image: bool = False
    selected_format: str | None = None
    selected_ocr_mode: str = "pr_tam_eng"
    created_at: float = 0.0


def _cleanup_path(path: Path) -> None:
    try:
        if path.is_dir():
            shutil.rmtree(path, ignore_errors=True)
        elif path.exists():
            path.unlink(missing_ok=True)
    except Exception as exc:  # noqa: BLE001
        logger.debug("Cleanup warning for %s: %s", path, exc)


def _format_size(num_bytes: int) -> str:
    if num_bytes < 1024:
        return f"{num_bytes} B"
    if num_bytes < 1024 * 1024:
        return f"{num_bytes / 1024:.1f} KB"
    return f"{num_bytes / (1024 * 1024):.2f} MB"


def _build_format_keyboard(job_id: str) -> InlineKeyboardMarkup:
    rows = [
        [
            InlineKeyboardButton(OUTPUT_FORMATS["pdf"].label, callback_data=f"fmt:{job_id}:pdf"),
            InlineKeyboardButton(OUTPUT_FORMATS["docx"].label, callback_data=f"fmt:{job_id}:docx"),
        ],
        [
            InlineKeyboardButton(OUTPUT_FORMATS["xlsx"].label, callback_data=f"fmt:{job_id}:xlsx"),
            InlineKeyboardButton(OUTPUT_FORMATS["jpg"].label, callback_data=f"fmt:{job_id}:jpg"),
        ],
        [
            InlineKeyboardButton("❌ Cancel", callback_data=f"cancel:{job_id}"),
        ],
    ]
    return InlineKeyboardMarkup(rows)


def _build_ocr_keyboard(job_id: str) -> InlineKeyboardMarkup:
    rows = [
        [
            InlineKeyboardButton(
                OCR_OPTIONS["pr_tam_eng"].label, callback_data=f"ocr:{job_id}:pr_tam_eng"
            ),
        ],
        [
            InlineKeyboardButton(
                OCR_OPTIONS["hw_tam_eng"].label, callback_data=f"ocr:{job_id}:hw_tam_eng"
            ),
        ],
        [
            InlineKeyboardButton(
                OCR_OPTIONS["pr_tam"].label, callback_data=f"ocr:{job_id}:pr_tam"
            ),
            InlineKeyboardButton(
                OCR_OPTIONS["hw_tam"].label, callback_data=f"ocr:{job_id}:hw_tam"
            ),
        ],
        [
            InlineKeyboardButton(
                OCR_OPTIONS["pr_eng"].label, callback_data=f"ocr:{job_id}:pr_eng"
            ),
            InlineKeyboardButton(
                OCR_OPTIONS["hw_eng"].label, callback_data=f"ocr:{job_id}:hw_eng"
            ),
        ],
        [
            InlineKeyboardButton("🔙 Change Format", callback_data=f"backfmt:{job_id}"),
            InlineKeyboardButton("❌ Cancel", callback_data=f"cancel:{job_id}"),
        ],
    ]
    return InlineKeyboardMarkup(rows)


def _build_language_keyboard(job: PendingJob, page: int = 1) -> InlineKeyboardMarkup:
    job_id = job.job_id
    rows: list[list[InlineKeyboardButton]] = []
    if page == 1:
        rows.append([
            InlineKeyboardButton(
                LANGUAGES["none"].label,
                callback_data=f"lang:{job_id}:none",
            )
        ])
        other_codes = [c for c in PRIMARY_LANGUAGE_CODES if c != "none"]
        for i in range(0, len(other_codes), 2):
            row = [
                InlineKeyboardButton(
                    LANGUAGES[code].label,
                    callback_data=f"lang:{job_id}:{code}",
                )
                for code in other_codes[i : i + 2]
            ]
            rows.append(row)
        rows.append([
            InlineKeyboardButton("🌍 More Languages ➡️", callback_data=f"page:{job_id}:2"),
        ])
    else:
        for i in range(0, len(MORE_LANGUAGE_CODES), 2):
            row = [
                InlineKeyboardButton(
                    LANGUAGES[code].label,
                    callback_data=f"lang:{job_id}:{code}",
                )
                for code in MORE_LANGUAGE_CODES[i : i + 2]
            ]
            rows.append(row)
        rows.append([
            InlineKeyboardButton("⬅️ Popular Languages", callback_data=f"page:{job_id}:1"),
        ])

    back_cb = f"backocr:{job_id}" if job.is_image else f"backfmt:{job_id}"
    back_label = "🔙 Change OCR Mode" if job.is_image else "🔙 Change Format"
    rows.append([
        InlineKeyboardButton(back_label, callback_data=back_cb),
        InlineKeyboardButton("❌ Cancel", callback_data=f"cancel:{job_id}"),
    ])
    return InlineKeyboardMarkup(rows)


def _get_jobs(context: ContextTypes.DEFAULT_TYPE) -> dict[str, PendingJob]:
    return context.bot_data.setdefault("pending_jobs", {})


def _drop_user_old_jobs(context: ContextTypes.DEFAULT_TYPE, user_id: int) -> None:
    jobs = _get_jobs(context)
    stale_ids = [
        jid
        for jid, job in jobs.items()
        if job.user_id == user_id or (time.time() - job.created_at > 3600)
    ]
    for jid in stale_ids:
        job = jobs.pop(jid, None)
        if job:
            _cleanup_path(job.file_path.parent)


async def cmd_start(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    if not update.message:
        return
    gemini_note = (
        "✅ *Gemini Free API:* Active (Translation + Handwritten OCR)"
        if has_gemini_ocr()
        else "ℹ️ *Gemini Free API:* Add `GEMINI_API_KEY` in `.env` for best Tamil translation & cursive handwriting OCR (Google GTX + offline Tesseract are active right now)."
    )
    welcome = (
        "👋 *வணக்கம்! File Converter, Translator & OCR Bot*\n\n"
        "நீங்கள் அனுப்பலாம்:\n"
        "• *Documents:* PDF (`.pdf`), Word (`.docx/.doc`), Excel (`.xlsx/.xls`)\n"
        "• *Images / Photos (OCR):* அச்சிடப்பட்ட அல்லது கையெழுத்துப் படங்கள் (`.jpg`, `.png`, `.webp`, etc.) — *தமிழ் & English*\n\n"
        "🎯 *Output Formats:* `PDF` | `Word (.docx)` | `Excel (.xlsx)` | **`JPG (.jpg)`**\n"
        "📑 *Exact Same Pages:* நீங்க upload பண்ணுற அதே page count-ல output ready ஆகும்!\n\n"
        "✨ *உதாரணங்கள்:*\n"
        "• English PDF (3 pages) → தமிழ் Word / PDF / JPG (3 pages!)\n"
        "• தமிழ்/English Photo → Word / PDF / Excel / JPG\n"
        "• Handwritten Note Photo → தமிழ் Word / PDF / Excel / JPG\n"
        "• Scanned PDF → Auto OCR → Word / PDF / Excel / JPG\n"
        "• English Excel → தமிழ் Excel (formulas preserved!)\n\n"
        f"📦 Max file size: *{MAX_FILE_SIZE_MB} MB*\n"
        f"{gemini_note}\n\n"
        "Use /help for commands or /languages for all supported languages."
    )
    await update.message.reply_text(welcome, parse_mode="Markdown")


async def cmd_help(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    if not update.message:
        return
    text = (
        "📖 *How to Use*\n\n"
        "*For Documents (PDF, Word, Excel):*\n"
        "1. Send your file.\n"
        "2. Select output format (`PDF` / `Word` / `Excel` / `JPG`).\n"
        "3. Select target language (or `No Translate`).\n\n"
        "*For Images & Handwritten Notes (OCR):*\n"
        "1. Send a photo or image file (`.jpg`, `.png`, `.webp`, `.bmp`, `.tiff`).\n"
        "2. Select output format (`PDF` / `Word` / `Excel` / `JPG`).\n"
        "3. Select OCR mode (`Printed` / `Handwritten` + `தமிழ் / English`).\n"
        "4. Select `No Translate` (keep extracted text) or translate to another language!\n\n"
        "💡 *Tips:*\n"
        "• Multi-page documents keep the **exact same page count** (`N → N`).\n"
        "• JPG exports send each page cleanly in order (zipped automatically if > 10 pages).\n"
        "• Scanned/image-only PDFs automatically trigger Tamil + English OCR.\n"
        "• Excel formulas (`=SUM(...)`) and numbers are preserved untouched.\n"
        "• Add `GEMINI_API_KEY` (free) in `.env` for best Tamil translation & handwritten OCR.\n\n"
        "*Commands:*\n"
        "/start — Welcome message\n"
        "/languages — List all supported languages\n"
        "/cancel — Cancel your pending upload\n"
        "/help — Show this help guide"
    )
    await update.message.reply_text(text, parse_mode="Markdown")


async def cmd_languages(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    if not update.message:
        return
    lines = ["🌍 *Supported Languages:*\n"]
    for code, lang in LANGUAGES.items():
        if code == "none":
            continue
        lines.append(f"• {lang.label} (`{code}`)")
    await update.message.reply_text("\n".join(lines), parse_mode="Markdown")


async def cmd_cancel(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    if not update.message or not update.effective_user:
        return
    _drop_user_old_jobs(context, update.effective_user.id)
    await update.message.reply_text("✅ Pending job cleared. Upload a new file or photo anytime!")


async def _register_upload(
    message,
    context: ContextTypes.DEFAULT_TYPE,
    user_id: int,
    file_id: str,
    filename: str,
    file_size: int | None,
) -> None:
    ext = Path(filename).suffix.lower()
    if ext not in SUPPORTED_INPUT_EXTS:
        supported_list = ", ".join(SUPPORTED_INPUT_EXTS.keys())
        await message.reply_text(
            f"⚠️ Sorry, `{ext or 'unknown'}` files are not supported.\n"
            f"Supported formats: {supported_list}",
            parse_mode="Markdown",
        )
        return

    if file_size and file_size > MAX_FILE_SIZE_BYTES:
        await message.reply_text(
            f"⚠️ File too large ({_format_size(file_size)}). "
            f"Maximum supported size is *{MAX_FILE_SIZE_MB} MB*.",
            parse_mode="Markdown",
        )
        return

    _drop_user_old_jobs(context, user_id)

    status_msg = await message.reply_text("📥 Downloading your file...")
    await context.bot.send_chat_action(chat_id=message.chat_id, action=ChatAction.TYPING)

    job_id = uuid.uuid4().hex[:10]
    job_dir = TEMP_DIR / f"in_{job_id}"
    job_dir.mkdir(parents=True, exist_ok=True)
    input_path = job_dir / f"input{ext}"

    try:
        tg_file = await context.bot.get_file(file_id)
        await tg_file.download_to_drive(custom_path=str(input_path))
    except Exception as exc:  # noqa: BLE001
        logger.exception("Failed to download Telegram file")
        _cleanup_path(job_dir)
        await status_msg.edit_text(f"❌ Download failed: {exc}")
        return

    actual_size = input_path.stat().st_size if input_path.exists() else (file_size or 0)
    is_image = ext in IMAGE_INPUT_EXTS
    job = PendingJob(
        job_id=job_id,
        user_id=user_id,
        file_path=input_path,
        original_filename=filename,
        file_size_bytes=actual_size,
        input_ext=ext,
        is_image=is_image,
        created_at=time.time(),
    )
    _get_jobs(context)[job_id] = job

    steps_label = "Step 1/3" if is_image else "Step 1/2"
    kind_note = " (OCR ready — தமிழ் & English)" if is_image else ""
    await status_msg.edit_text(
        f"✅ *File received:* `{filename}`\n"
        f"• Type: *{SUPPORTED_INPUT_EXTS[ext]}*{kind_note}  |  Size: *{_format_size(actual_size)}*\n\n"
        f"👇 *{steps_label}: Output format select pannunga:*",
        parse_mode="Markdown",
        reply_markup=_build_format_keyboard(job_id),
    )


async def handle_document(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    message = update.message
    user = update.effective_user
    if not message or not message.document or not user:
        return
    doc = message.document
    filename = doc.file_name or f"document_{uuid.uuid4().hex[:6]}"
    await _register_upload(message, context, user.id, doc.file_id, filename, doc.file_size)


async def handle_photo(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    message = update.message
    user = update.effective_user
    if not message or not message.photo or not user:
        return
    # Telegram sends multiple sizes; pick the highest resolution
    photo = message.photo[-1]
    filename = f"photo_{uuid.uuid4().hex[:6]}.jpg"
    await _register_upload(message, context, user.id, photo.file_id, filename, photo.file_size)


async def handle_non_document(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    if not update.message:
        return
    await update.message.reply_text(
        "📎 Please send a *PDF, Word (.docx/.doc), Excel (.xlsx/.xls)* file, "
        "or a *photo/image* (printed or handwritten Tamil/English) for OCR.\n"
        "Use /help for details.",
        parse_mode="Markdown",
    )


async def handle_callback(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    query = update.callback_query
    if not query or not query.data:
        return
    await query.answer()

    parts = query.data.split(":", 2)
    action = parts[0]
    job_id = parts[1] if len(parts) > 1 else ""
    value = parts[2] if len(parts) > 2 else ""

    jobs = _get_jobs(context)
    job = jobs.get(job_id)

    if action == "cancel":
        if job and job.user_id == query.from_user.id:
            jobs.pop(job_id, None)
            _cleanup_path(job.file_path.parent)
        await query.edit_message_text("❌ Cancelled. Upload another file or photo anytime!")
        return

    if not job or not job.file_path.exists():
        await query.edit_message_text(
            "⏳ This session expired. Please upload the file or photo again!"
        )
        return

    if job.user_id != query.from_user.id:
        await query.answer("This menu belongs to another user.", show_alert=True)
        return

    if action == "backfmt":
        steps_label = "Step 1/3" if job.is_image else "Step 1/2"
        await query.edit_message_text(
            f"📄 *File:* `{job.original_filename}`\n\n"
            f"👇 *{steps_label}: Output format select pannunga:*",
            parse_mode="Markdown",
            reply_markup=_build_format_keyboard(job_id),
        )
        return

    if action == "backocr":
        fmt_label = OUTPUT_FORMATS[job.selected_format].label if job.selected_format else "Selected"
        await query.edit_message_text(
            f"🖼️ *Image:* `{job.original_filename}`\n"
            f"🎯 *Output format:* {fmt_label}\n\n"
            "👇 *Step 2/3: OCR mode select pannunga (Printed / Handwritten):*",
            parse_mode="Markdown",
            reply_markup=_build_ocr_keyboard(job_id),
        )
        return

    if action == "fmt":
        if value not in OUTPUT_FORMATS:
            await query.edit_message_text("⚠️ Invalid format selected.")
            return
        job.selected_format = value
        fmt_info = OUTPUT_FORMATS[value]
        if job.is_image:
            ai_hint = (
                "\n_(AI Handwriting OCR active)_"
                if has_gemini_ocr()
                else "\n_(Tip: Add `GEMINI_API_KEY` in `.env` for best handwritten OCR)_"
            )
            await query.edit_message_text(
                f"🖼️ *Image:* `{job.original_filename}`\n"
                f"🎯 *Output format:* {fmt_info.label}{ai_hint}\n\n"
                "👇 *Step 2/3: OCR mode select pannunga:*",
                parse_mode="Markdown",
                reply_markup=_build_ocr_keyboard(job_id),
            )
        else:
            await query.edit_message_text(
                f"📄 *File:* `{job.original_filename}`\n"
                f"🎯 *Output format:* {fmt_info.label}\n\n"
                "👇 *Step 2/2: Target language select pannunga:*",
                parse_mode="Markdown",
                reply_markup=_build_language_keyboard(job, page=1),
            )
        return

    if action == "ocr":
        if value not in OCR_OPTIONS:
            await query.edit_message_text("⚠️ Invalid OCR mode selected.")
            return
        job.selected_ocr_mode = value
        ocr_info = OCR_OPTIONS[value]
        fmt_label = OUTPUT_FORMATS[job.selected_format].label if job.selected_format else "Selected"
        await query.edit_message_text(
            f"🖼️ *Image:* `{job.original_filename}`\n"
            f"🎯 *Output format:* {fmt_label}\n"
            f"🔎 *OCR mode:* {ocr_info.label}\n\n"
            "👇 *Step 3/3: Target language select pannunga:*\n"
            "_(Choose `No Translate` to keep the extracted text as-is)_",
            parse_mode="Markdown",
            reply_markup=_build_language_keyboard(job, page=1),
        )
        return

    if action == "page":
        page = 2 if value == "2" else 1
        fmt_label = OUTPUT_FORMATS[job.selected_format].label if job.selected_format else "Selected"
        header = f"🎯 *Output format:* {fmt_label}"
        if job.is_image:
            header += f"\n🔎 *OCR mode:* {OCR_OPTIONS[job.selected_ocr_mode].label}"
        step_label = "Step 3/3" if job.is_image else "Step 2/2"
        await query.edit_message_text(
            f"📄 *File:* `{job.original_filename}`\n"
            f"{header}\n\n"
            f"👇 *{step_label}: Target language select pannunga:*",
            parse_mode="Markdown",
            reply_markup=_build_language_keyboard(job, page=page),
        )
        return

    if action == "lang":
        if value not in LANGUAGES:
            await query.edit_message_text("⚠️ Invalid language selected.")
            return
        if not job.selected_format:
            await query.edit_message_text(
                "Please choose an output format first.",
                reply_markup=_build_format_keyboard(job_id),
            )
            return

        # Pop job immediately so double-taps can't trigger duplicate work
        jobs.pop(job_id, None)
        await _execute_job(query, context, job, job.selected_format, value)


async def _execute_job(
    query,
    context: ContextTypes.DEFAULT_TYPE,
    job: PendingJob,
    target_format: str,
    target_lang: str,
) -> None:
    fmt_info = OUTPUT_FORMATS[target_format]
    lang_info = LANGUAGES[target_lang]
    chat_id = query.message.chat_id
    started = time.monotonic()

    if job.is_image:
        ocr_desc = OCR_OPTIONS[job.selected_ocr_mode].description
        action_text = (
            f"running *{ocr_desc} OCR* → *{fmt_info.short_name}* & translating to *{lang_info.english_name}*"
            if target_lang != "none"
            else f"running *{ocr_desc} OCR* → *{fmt_info.short_name}*"
        )
    else:
        action_text = (
            f"converting to *{fmt_info.short_name}* & translating to *{lang_info.english_name}*"
            if target_lang != "none"
            else f"converting to *{fmt_info.short_name}*"
        )

    await query.edit_message_text(
        f"⏳ *Processing...*\n"
        f"`{job.original_filename}` → {action_text}\n"
        "Please wait a moment...",
        parse_mode="Markdown",
    )

    loop = asyncio.get_running_loop()
    last_edit = [0.0]

    def on_status(msg: str) -> None:
        now = time.monotonic()
        if now - last_edit[0] < 2.0:
            return
        last_edit[0] = now

        async def _update() -> None:
            try:
                await query.edit_message_text(
                    f"⏳ *Processing...*\n`{job.original_filename}`\n\n{msg}",
                    parse_mode="Markdown",
                )
            except Exception:  # noqa: BLE001
                pass

        asyncio.run_coroutine_threadsafe(_update(), loop)

    out_work_dir = TEMP_DIR / f"out_{job.job_id}"
    try:
        await context.bot.send_chat_action(chat_id=chat_id, action=ChatAction.UPLOAD_DOCUMENT)
        result = await asyncio.to_thread(
            convert_and_translate,
            job.file_path,
            job.original_filename,
            target_format,
            target_lang,
            out_work_dir,
            on_status,
            job.selected_ocr_mode,
        )

        elapsed = time.monotonic() - started
        caption_lines = [
            f"✅ *Done in {elapsed:.1f}s!*",
            f"📄 {result.source_format} → *{fmt_info.short_name}*",
        ]
        if result.source_pages and result.output_pages:
            match_tag = "exact match" if result.source_pages == result.output_pages else "auto-fitted"
            caption_lines.append(
                f"📑 Pages: *{result.source_pages} → {result.output_pages}* ({match_tag})"
            )
        if result.ocr_engine:
            caption_lines.append(f"🔎 OCR Engine: `{result.ocr_engine}`")
        if target_lang != "none":
            backend_str = f" via `{result.translation_backend}`" if result.translation_backend else ""
            caption_lines.append(
                f"🌐 Language: *{lang_info.english_name}* ({result.translated_segments} segments){backend_str}"
            )
        else:
            caption_lines.append("🌐 Translation: *None (Keep Original)*")

        if result.warnings:
            caption_lines.append("")
            for warn in result.warnings:
                caption_lines.append(f"⚠️ {warn}")

        full_caption = "\n".join(caption_lines)
        out_files = result.output_paths or [result.output_path]

        await context.bot.send_chat_action(chat_id=chat_id, action=ChatAction.UPLOAD_DOCUMENT)
        if target_format == "jpg" and len(out_files) > 10:
            # Pack >10 JPG pages into one clean ZIP archive
            stem = Path(job.original_filename).stem[:45]
            zip_path = out_work_dir / f"{stem}_{target_lang}_jpg_pages.zip"
            with zipfile.ZipFile(str(zip_path), "w", compression=zipfile.ZIP_DEFLATED) as zf:
                for p in out_files:
                    zf.write(str(p), arcname=p.name)
            with zip_path.open("rb") as fh:
                await context.bot.send_document(
                    chat_id=chat_id,
                    document=fh,
                    filename=zip_path.name,
                    caption=f"{full_caption}\n\n📦 {len(out_files)} JPG pages packed in ZIP.",
                    parse_mode="Markdown",
                )
            done_summary = f"`{zip_path.name}` ({len(out_files)} pages)"
        elif len(out_files) == 1:
            with out_files[0].open("rb") as fh:
                await context.bot.send_document(
                    chat_id=chat_id,
                    document=fh,
                    filename=out_files[0].name,
                    caption=full_caption,
                    parse_mode="Markdown",
                )
            done_summary = f"`{out_files[0].name}`"
        else:
            # Send 2-10 JPG pages individually as uncompressed documents in exact order
            for idx, page_file in enumerate(out_files, start=1):
                cap = full_caption if idx == 1 else f"📄 Page {idx}/{len(out_files)}"
                with page_file.open("rb") as fh:
                    await context.bot.send_document(
                        chat_id=chat_id,
                        document=fh,
                        filename=page_file.name,
                        caption=cap,
                        parse_mode="Markdown",
                    )
            done_summary = f"{len(out_files)} JPG page(s)"

        await query.edit_message_text(
            f"✅ Finished! Sent {done_summary} above.",
            parse_mode="Markdown",
        )
    except ConversionError as exc:
        logger.warning("Conversion error for %s: %s", job.original_filename, exc)
        await query.edit_message_text(f"❌ *Conversion Error:*\n{exc}", parse_mode="Markdown")
    except Exception as exc:  # noqa: BLE001
        logger.exception("Unexpected error processing %s", job.original_filename)
        await query.edit_message_text(
            f"❌ Something went wrong while processing your file:\n`{exc}`",
            parse_mode="Markdown",
        )
    finally:
        _cleanup_path(job.file_path.parent)
        _cleanup_path(out_work_dir)


class _HealthHandler(BaseHTTPRequestHandler):
    def _is_health_path(self) -> bool:
        path = self.path.split("?", 1)[0]
        return path in ("/", "/health", "/healthz")

    def do_HEAD(self) -> None:  # noqa: N802
        if self._is_health_path():
            self.send_response(200)
            self.send_header("Content-Type", "text/plain; charset=utf-8")
            self.end_headers()
        else:
            self.send_response(404)
            self.end_headers()

    def do_GET(self) -> None:  # noqa: N802
        if self._is_health_path():
            body = b"OK - Telegram File Converter, Translator & OCR Bot"
            self.send_response(200)
            self.send_header("Content-Type", "text/plain; charset=utf-8")
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)
        else:
            self.send_response(404)
            self.end_headers()

    def log_message(self, format: str, *args) -> None:  # noqa: A002
        return


def _start_health_server() -> None:
    port_str = os.getenv("PORT", "").strip()
    if not port_str:
        return
    try:
        port = int(port_str)
    except ValueError:
        logger.warning("Ignoring invalid PORT value: %s", port_str)
        return
    server = ThreadingHTTPServer(("0.0.0.0", port), _HealthHandler)
    thread = threading.Thread(target=server.serve_forever, daemon=True)
    thread.start()
    logger.info("Health HTTP server listening on port %d (/health)", port)


def main() -> None:
    if not BOT_TOKEN or BOT_TOKEN == "your_telegram_bot_token_here":
        raise SystemExit(
            "ERROR: TELEGRAM_BOT_TOKEN is not set.\n"
            "1. Create a bot via @BotFather on Telegram.\n"
            "2. Copy .env.example to .env and set TELEGRAM_BOT_TOKEN=<your_token>."
        )

    TEMP_DIR.mkdir(parents=True, exist_ok=True)
    lo_path = find_libreoffice()
    tess_path = find_tesseract()
    logger.info("LibreOffice: %s", lo_path or "NOT FOUND")
    logger.info("Tesseract OCR: %s", tess_path or "NOT FOUND")
    logger.info(
        "Gemini Free API (translation + handwriting OCR): %s",
        "ENABLED" if has_gemini_ocr() else "DISABLED (set GEMINI_API_KEY in .env to enable)",
    )

    _start_health_server()

    app = Application.builder().token(BOT_TOKEN).build()

    app.add_handler(CommandHandler("start", cmd_start))
    app.add_handler(CommandHandler("help", cmd_help))
    app.add_handler(CommandHandler("languages", cmd_languages))
    app.add_handler(CommandHandler("cancel", cmd_cancel))
    app.add_handler(MessageHandler(filters.Document.ALL, handle_document))
    app.add_handler(MessageHandler(filters.PHOTO, handle_photo))
    app.add_handler(
        MessageHandler(
            (filters.TEXT | filters.AUDIO | filters.VIDEO) & ~filters.COMMAND,
            handle_non_document,
        )
    )
    app.add_handler(CallbackQueryHandler(handle_callback))

    logger.info("Telegram File Converter, Translator & OCR Bot is running...")
    app.run_polling(drop_pending_updates=True)


if __name__ == "__main__":
    main()
