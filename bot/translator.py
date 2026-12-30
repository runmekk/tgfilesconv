from __future__ import annotations

import json
import logging
import re
import time
import urllib.error
import urllib.parse
import urllib.request
from typing import Callable, Iterable

from deep_translator import GoogleTranslator

from .config import GEMINI_API_KEY, GEMINI_MODEL, LANGUAGES, has_gemini_ocr

logger = logging.getLogger(__name__)

# Delimiter chosen to survive machine translation cleanly;
# if a batch response drops/alters a marker, we automatically fall back to per-item translation.
_BATCH_SEP = "\n<<<TB99>>>\n"
_SEP_SPLIT_RE = re.compile(r"\s*<<<\s*TB99\s*>>>\s*")
_MAX_CHUNK_CHARS = 3800
_HTTP_TIMEOUT = 25

_URL_RE = re.compile(r"^(?:https?://|www\.)\S+$", re.IGNORECASE)
_EMAIL_RE = re.compile(r"^[\w.+-]+@[\w-]+\.[\w.-]+$")
_NON_TEXT_RE = re.compile(
    r"^[\s\d.,:/\\\-+()[\]{}%$€£₹¥#@!&*?=<>|~^'\"_;•·—–°×÷]+$"
)
_HAS_LETTER_RE = re.compile(r"[^\W\d_]", re.UNICODE)


def should_translate(text: str) -> bool:
    """Return True if text contains meaningful human-language content to translate."""
    stripped = text.strip()
    if not stripped:
        return False
    if stripped.startswith("="):
        return False
    if _URL_RE.match(stripped) or _EMAIL_RE.match(stripped):
        return False
    if _NON_TEXT_RE.match(stripped):
        return False
    if not _HAS_LETTER_RE.search(stripped):
        return False
    return True


def _split_long_text(text: str, max_chars: int = _MAX_CHUNK_CHARS) -> list[str]:
    """Split text exceeding max_chars cleanly on newlines or sentence boundaries."""
    if len(text) <= max_chars:
        return [text]

    parts: list[str] = []
    remaining = text
    while len(remaining) > max_chars:
        window = remaining[:max_chars]
        cut = max(
            window.rfind("\n"),
            window.rfind(". "),
            window.rfind("? "),
            window.rfind("! "),
            window.rfind("। "),
        )
        if cut < max_chars // 3:
            cut = window.rfind(" ")
        if cut < max_chars // 4:
            cut = max_chars
        else:
            cut += 1
        parts.append(remaining[:cut])
        remaining = remaining[cut:]
    if remaining:
        parts.append(remaining)
    return parts


def _strip_json_fences(raw: str) -> str:
    cleaned = raw.strip()
    if cleaned.startswith("```"):
        cleaned = re.sub(r"^```(?:json)?\s*", "", cleaned, flags=re.IGNORECASE)
        cleaned = re.sub(r"\s*```$", "", cleaned)
    return cleaned.strip()


def _translate_batch_via_gemini(items: list[str], target_lang: str) -> list[str]:
    """
    Translate a batch of strings in ONE call using Gemini Free API (JSON array in -> JSON array out).
    Produces very natural Tamil and keeps numbers/codes/line breaks accurate.
    """
    if not has_gemini_ocr():
        raise RuntimeError("GEMINI_API_KEY is not configured.")

    lang_opt = LANGUAGES.get(target_lang)
    target_name = lang_opt.english_name if lang_opt else target_lang

    prompt = (
        f"You are a professional document translator. Translate every string in the input JSON array "
        f"into natural, accurate {target_name}. "
        "Keep proper nouns, numbers, dates, units, and line breaks intact. "
        "If an item is already in the target language, return it cleanly as-is. "
        "Do NOT merge, split, skip, or add items. "
        "Return ONLY a JSON object with this exact schema: "
        '{"translations": ["...", "..."]} '
        f"containing EXACTLY {len(items)} strings in the same order.\n\n"
        f"Input JSON array:\n{json.dumps(items, ensure_ascii=False)}"
    )

    payload = {
        "contents": [{"parts": [{"text": prompt}]}],
        "generationConfig": {
            "temperature": 0.1,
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
        with urllib.request.urlopen(req, timeout=45) as resp:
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
        raise RuntimeError("Gemini returned no translation candidates.")
    parts = candidates[0].get("content", {}).get("parts") or []
    raw_text = "".join(p.get("text", "") for p in parts if isinstance(p, dict)).strip()
    parsed = json.loads(_strip_json_fences(raw_text))
    translations = parsed.get("translations") if isinstance(parsed, dict) else parsed
    if not isinstance(translations, list) or len(translations) != len(items):
        raise RuntimeError(
            f"Gemini translation count mismatch (expected {len(items)}, got "
            f"{len(translations) if isinstance(translations, list) else type(translations).__name__})"
        )
    return [("" if t is None else str(t)).strip() or orig for orig, t in zip(items, translations)]


def _translate_via_gtx(text: str, target_lang: str, source_lang: str = "auto") -> str:
    """Translate using Google Translate's JSON gtx endpoint via POST (no URL length limit)."""
    url = "https://translate.googleapis.com/translate_a/single"
    params = urllib.parse.urlencode(
        {
            "client": "gtx",
            "sl": source_lang,
            "tl": target_lang,
            "dt": "t",
            "q": text,
        }
    ).encode("utf-8")
    req = urllib.request.Request(
        url,
        data=params,
        headers={
            "User-Agent": "Mozilla/5.0",
            "Content-Type": "application/x-www-form-urlencoded; charset=UTF-8",
        },
        method="POST",
    )
    with urllib.request.urlopen(req, timeout=_HTTP_TIMEOUT) as resp:
        payload = json.loads(resp.read().decode("utf-8"))
    if not payload or not isinstance(payload, list) or not payload[0]:
        raise RuntimeError("Empty response from Google GTX endpoint")
    translated = "".join(segment[0] for segment in payload[0] if segment and segment[0])
    if not translated:
        raise RuntimeError("Blank translation returned by Google GTX endpoint")
    return translated


def _translate_via_mymemory(text: str, target_lang: str, source_lang: str = "auto") -> str:
    """Fallback translation via MyMemory public REST API (expects explicit source language)."""
    src = "en" if source_lang == "auto" else source_lang
    q = urllib.parse.quote(text[:500])
    langpair = urllib.parse.quote(f"{src}|{target_lang}")
    url = f"https://api.mymemory.translated.net/get?q={q}&langpair={langpair}"
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
    with urllib.request.urlopen(req, timeout=_HTTP_TIMEOUT) as resp:
        data = json.loads(resp.read().decode("utf-8"))
    if data.get("responseStatus") != 200:
        raise RuntimeError(f"MyMemory status {data.get('responseStatus')}")
    translated = data.get("responseData", {}).get("translatedText", "")
    if not translated:
        raise RuntimeError("Empty response from MyMemory")
    return translated


class DocumentTranslator:
    """
    Per-job caching translator with multi-backend fallback:
      1. Gemini Free API (gemini-2.5-flash) when GEMINI_API_KEY is set (JSON batching)
      2. Google Translate JSON endpoint (client=gtx)
      3. deep-translator GoogleTranslator
      4. MyMemory REST API (for short segments)
    """

    def __init__(
        self,
        target_lang: str,
        source_lang: str = "auto",
        max_retries: int = 3,
        delay_between_batches: float = 0.08,
    ) -> None:
        self.target_lang = target_lang
        self.source_lang = source_lang
        self.max_retries = max_retries
        self.delay_between_batches = delay_between_batches
        self._cache: dict[str, str] = {}
        self._deep_gt: GoogleTranslator | None = None
        self.translated_count = 0
        self.failed_count = 0
        self.backend_used = (
            f"Gemini ({GEMINI_MODEL})" if has_gemini_ocr() else "Google GTX"
        )

    def _get_deep_gt(self) -> GoogleTranslator:
        if self._deep_gt is None:
            self._deep_gt = GoogleTranslator(source=self.source_lang, target=self.target_lang)
        return self._deep_gt

    def _raw_translate(self, text: str) -> tuple[str, bool]:
        """Translate a single string (<= max_chars). Returns (translated_text, succeeded)."""
        last_err: Exception | None = None

        # Primary when configured: Gemini Free API
        if has_gemini_ocr():
            try:
                res = _translate_batch_via_gemini([text], self.target_lang)[0]
                self.backend_used = f"Gemini ({GEMINI_MODEL})"
                return res, True
            except Exception as exc:  # noqa: BLE001
                last_err = exc
                logger.warning(
                    "Gemini single translation failed for %s: %s (falling back to GTX)",
                    self.target_lang,
                    exc,
                )

        # Fallback 1: Google GTX JSON API (with retries)
        for attempt in range(1, self.max_retries + 1):
            try:
                res = _translate_via_gtx(text, self.target_lang, self.source_lang)
                if not has_gemini_ocr():
                    self.backend_used = "Google GTX"
                return res, True
            except Exception as exc:  # noqa: BLE001
                last_err = exc
                wait = min(0.5 * (2 ** (attempt - 1)), 3.0)
                logger.warning(
                    "GTX attempt %d/%d failed for %s: %s (retrying in %.1fs)",
                    attempt,
                    self.max_retries,
                    self.target_lang,
                    exc,
                    wait,
                )
                time.sleep(wait)

        # Fallback 2: deep-translator GoogleTranslator
        try:
            res = self._get_deep_gt().translate(text)
            if res:
                return res, True
        except Exception as exc:  # noqa: BLE001
            last_err = exc
            logger.warning("deep-translator fallback failed for %s: %s", self.target_lang, exc)

        # Fallback 3: MyMemory REST API (only for short text <= 500 chars)
        if len(text) <= 500:
            try:
                return _translate_via_mymemory(text, self.target_lang, self.source_lang), True
            except Exception as exc:  # noqa: BLE001
                last_err = exc
                logger.warning("MyMemory fallback failed for %s: %s", self.target_lang, exc)

        logger.error("All translation backends failed for %s: %s", self.target_lang, last_err)
        return text, False

    def translate_one(self, text: str) -> str:
        """Translate one string while preserving leading/trailing whitespace."""
        if not should_translate(text):
            return text

        leading_len = len(text) - len(text.lstrip())
        trailing_len = len(text) - len(text.rstrip())
        leading = text[:leading_len]
        trailing = text[len(text) - trailing_len :] if trailing_len else ""
        core = text.strip()

        if core in self._cache:
            return f"{leading}{self._cache[core]}{trailing}"

        chunks = _split_long_text(core)
        out_chunks: list[str] = []
        all_ok = True
        for chunk in chunks:
            t_chunk, ok = self._raw_translate(chunk)
            out_chunks.append(t_chunk)
            if not ok:
                all_ok = False

        translated = "".join(out_chunks).strip() or core
        self._cache[core] = translated
        if all_ok:
            self.translated_count += 1
        else:
            self.failed_count += 1
        return f"{leading}{translated}{trailing}"

    def _translate_batch(self, items: list[str]) -> list[tuple[str, bool]]:
        """Translate a batch of short unique strings via Gemini JSON batch or GTX delimiter."""
        if has_gemini_ocr():
            try:
                results = _translate_batch_via_gemini(items, self.target_lang)
                self.backend_used = f"Gemini ({GEMINI_MODEL})"
                return [(r, True) for r in results]
            except Exception as exc:  # noqa: BLE001
                logger.warning(
                    "Gemini batch translation failed (%s); falling back to GTX.", exc
                )

        if len(items) == 1:
            return [self._raw_translate(items[0])]

        joined = _BATCH_SEP.join(items)
        translated_joined, ok = self._raw_translate(joined)
        if ok:
            split_parts = _SEP_SPLIT_RE.split(translated_joined)
            if len(split_parts) == len(items):
                return [(part.strip() or orig, True) for orig, part in zip(items, split_parts)]
            logger.debug(
                "Batch delimiter mismatch (expected %d, got %d); falling back to single calls",
                len(items),
                len(split_parts),
            )
            return [self._raw_translate(item) for item in items]

        return [(item, False) for item in items]

    def translate_many(
        self,
        texts: Iterable[str],
        on_progress: Callable[[int, int], None] | None = None,
    ) -> dict[str, str]:
        """
        Translate an iterable of strings in deduplicated batches.
        Returns a mapping from original stripped string -> translated stripped string.
        """
        unique_cores: list[str] = []
        seen: set[str] = set()
        for t in texts:
            if not t or not should_translate(t):
                continue
            core = t.strip()
            if core in self._cache or core in seen:
                continue
            seen.add(core)
            unique_cores.append(core)

        total = len(unique_cores)
        if total == 0:
            return self._cache

        long_items: list[str] = []
        short_items: list[str] = []
        for item in unique_cores:
            if len(item) > 1500 or "TB99" in item or "<<<" in item:
                long_items.append(item)
            else:
                short_items.append(item)

        done = 0
        # Gemini handles larger batches cleanly in one API call (great for free tier RPM!)
        max_batch_items = 40 if has_gemini_ocr() else 25
        max_batch_chars = 6500 if has_gemini_ocr() else _MAX_CHUNK_CHARS

        current_batch: list[str] = []
        current_len = 0
        batches: list[list[str]] = []
        for item in short_items:
            added_len = len(item) + len(_BATCH_SEP)
            if current_batch and (
                current_len + added_len > max_batch_chars or len(current_batch) >= max_batch_items
            ):
                batches.append(current_batch)
                current_batch = [item]
                current_len = len(item)
            else:
                current_batch.append(item)
                current_len += added_len
        if current_batch:
            batches.append(current_batch)

        for batch in batches:
            results = self._translate_batch(batch)
            for orig, (trans, ok) in zip(batch, results):
                self._cache[orig] = trans
                if ok:
                    self.translated_count += 1
                else:
                    self.failed_count += 1
            done += len(batch)
            if on_progress:
                on_progress(done, total)
            if self.delay_between_batches > 0 and done < total:
                time.sleep(self.delay_between_batches)

        for item in long_items:
            self.translate_one(item)
            done += 1
            if on_progress:
                on_progress(done, total)

        return self._cache

    def lookup(self, text: str) -> str:
        """Return translated version using cache (preserving edge spaces), or translate_one if missing."""
        if not should_translate(text):
            return text
        leading_len = len(text) - len(text.lstrip())
        trailing_len = len(text) - len(text.rstrip())
        leading = text[:leading_len]
        trailing = text[len(text) - trailing_len :] if trailing_len else ""
        core = text.strip()
        if core in self._cache:
            return f"{leading}{self._cache[core]}{trailing}"
        return self.translate_one(text)
