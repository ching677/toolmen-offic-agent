from __future__ import annotations

import base64
import hashlib
import re
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path
from typing import Any

import pymupdf as fitz
from openai import OpenAI

from .config import (
    OCR_CACHE_DIR,
    WORKSPACE_DIR,
    AppConfig,
    ensure_dirs,
    load_config,
    safe_resolve_path,
)
from .office.common import parse_page_ranges, render_pdf_pages_to_pngs

_CJK_RE = re.compile(r"[\u4e00-\u9fff\u3400-\u4dbf\uf900-\ufaff]")
_PUA_RE = re.compile(r"[\ue000-\uf8ff]")
_LATIN_WORD_RE = re.compile(r"[a-zA-Z]{3,}")
_DIGIT_TOKEN_RE = re.compile(r"\d+")

_OCR_PROMPT = (
    "Extract all content from this document page image accurately as clean Markdown. "
    "Preserve Traditional/Simplified Chinese characters, English terms, numbers, headings, "
    "lists, tables (use Markdown tables), and mathematical formulas exactly as shown. "
    "Do not summarize, translate, or invent any text that is not in the image. "
    "Output only the extracted Markdown content."
)


def detect_garbled_or_empty_page(
    text: str,
    has_images: bool = False,
) -> tuple[bool, str]:
    stripped = (text or "").strip()
    if len(stripped) < 30:
        return True, f"text too short ({len(stripped)} chars, likely scanned page)"

    total_len = len(stripped)
    bad_chars = stripped.count("\ufffd")
    pua_chars = len(_PUA_RE.findall(stripped))
    ctrl_chars = sum(1 for ch in stripped if ord(ch) < 32 and ch not in "\n\r\t")

    if bad_chars > 0 and (bad_chars / total_len > 0.02 or bad_chars >= 3):
        return True, f"contains {bad_chars} replacement chars (\\ufffd)"
    if pua_chars >= 5 and pua_chars / total_len > 0.05:
        return True, f"contains {pua_chars} private-use-area chars"
    if ctrl_chars >= 5 and ctrl_chars / total_len > 0.05:
        return True, f"contains {ctrl_chars} control chars"

    cjk_count = len(_CJK_RE.findall(stripped))
    latin_words = _LATIN_WORD_RE.findall(stripped)
    digit_tokens = _DIGIT_TOKEN_RE.findall(stripped)
    tokens = stripped.split()

    # Heuristic for missing CJK ToUnicode map: lots of isolated digits/short tokens,
    # zero CJK characters, and very few real Latin words (e.g. "2005 6 62 6 ...").
    if cjk_count == 0 and len(tokens) >= 8:
        single_or_digit_ratio = sum(
            1 for t in tokens if len(t) <= 2 or t.isdigit() or re.fullmatch(r"[\d.,;:/()%-]+", t)
        ) / len(tokens)
        if single_or_digit_ratio >= 0.7 and len(digit_tokens) >= 4 and len(latin_words) <= 3:
            return (
                True,
                "likely missing CJK ToUnicode map (numbers/punctuation only, no CJK or prose)",
            )
        if has_images and len(latin_words) <= 2 and len(stripped) < 120:
            return True, "sparse fragmented text on image-heavy page"

    return False, ""


def _file_sha256(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()[:16]


def call_chandra_ocr(image_bytes: bytes, config: AppConfig | None = None) -> str:
    cfg = config or load_config()
    base_url = cfg.effective_ocr_base_url()
    if not base_url:
        raise RuntimeError("OCR endpoint not configured (set OCR_BASE_URL or LITELLM_BASE_URL).")
    if not cfg.ocr_model:
        raise RuntimeError("OCR_MODEL is not configured.")

    b64 = base64.b64encode(image_bytes).decode("ascii")
    client = OpenAI(
        base_url=base_url,
        api_key=cfg.effective_ocr_api_key(),
        timeout=120.0,
    )
    resp = client.chat.completions.create(
        model=cfg.ocr_model,
        temperature=0.0,
        max_tokens=4096,
        messages=[
            {
                "role": "user",
                "content": [
                    {"type": "text", "text": _OCR_PROMPT},
                    {
                        "type": "image_url",
                        "image_url": {"url": f"data:image/png;base64,{b64}"},
                    },
                ],
            }
        ],
    )
    content = resp.choices[0].message.content
    return (content or "").strip()


def read_pdf(
    path: str,
    pages: str | None = None,
    mode: str = "auto",
    dpi: int = 180,
    save_output: bool = True,
    config: AppConfig | None = None,
) -> dict[str, Any]:
    ensure_dirs()
    cfg = config or load_config()
    pdf_path = safe_resolve_path(path, must_exist=True)
    mode_norm = (mode or "auto").strip().lower()
    if mode_norm not in ("auto", "text", "ocr"):
        raise ValueError("mode must be one of: auto, text, ocr")

    file_hash = _file_sha256(pdf_path)
    doc = fitz.open(str(pdf_path))
    page_results: list[dict[str, Any]] = []
    ocr_jobs: list[tuple[int, int, bytes, Path]] = []

    try:
        total_pages = doc.page_count
        selected = parse_page_ranges(pages, total_pages)
        if not selected:
            raise ValueError(f"No valid pages in range '{pages}' (total pages: {total_pages})")

        zoom = max(1.0, min(4.0, dpi / 72.0))
        matrix = fitz.Matrix(zoom, zoom)

        # Pass 1 (main thread): PyMuPDF Document is not thread-safe, so extract text
        # and render PNG bytes for OCR-bound pages before spawning worker threads.
        for page_num in selected:
            page = doc.load_page(page_num - 1)
            cache_file = OCR_CACHE_DIR / f"{file_hash}_p{page_num}.md"
            raw_text = page.get_text("text") or ""
            has_images = len(page.get_images()) > 0
            method = "text"
            reason = ""
            final_text = raw_text.strip()

            need_ocr = False
            if mode_norm == "ocr":
                need_ocr = True
                reason = "requested mode=ocr"
            elif mode_norm == "auto":
                need_ocr, reason = detect_garbled_or_empty_page(raw_text, has_images=has_images)

            slot_idx = len(page_results)
            entry: dict[str, Any] = {
                "page": page_num,
                "method": method,
                "chars": len(final_text),
                "text": final_text,
            }
            if reason:
                entry["trigger_reason"] = reason

            if need_ocr:
                if cache_file.exists():
                    cached_text = cache_file.read_text(encoding="utf-8")
                    entry["text"] = cached_text
                    entry["chars"] = len(cached_text)
                    entry["method"] = "ocr_cached"
                else:
                    pix = page.get_pixmap(matrix=matrix, alpha=False)
                    png_bytes = pix.tobytes("png")
                    ocr_jobs.append((slot_idx, page_num, png_bytes, cache_file))

            page_results.append(entry)
    finally:
        doc.close()

    # Pass 2: Run Chandra OCR HTTP calls concurrently while keeping original page order.
    if ocr_jobs:
        workers = max(1, min(cfg.ocr_concurrency, len(ocr_jobs)))
        with ThreadPoolExecutor(max_workers=workers) as pool:
            future_map = {
                pool.submit(call_chandra_ocr, png_bytes, cfg): (slot_idx, cache_file)
                for slot_idx, _page_num, png_bytes, cache_file in ocr_jobs
            }
            for fut in as_completed(future_map):
                slot_idx, cache_file = future_map[fut]
                entry = page_results[slot_idx]
                try:
                    ocr_text = fut.result()
                    if ocr_text:
                        cache_file.write_text(ocr_text, encoding="utf-8")
                        entry["text"] = ocr_text
                        entry["chars"] = len(ocr_text)
                        entry["method"] = "chandra_ocr"
                    else:
                        entry["ocr_error"] = "Chandra OCR returned empty text"
                        entry["hint"] = "OCR failed; try pdf_to_images to inspect this page visually."
                        entry["method"] = "text_fallback"
                except Exception as exc:
                    entry["ocr_error"] = str(exc)
                    entry["hint"] = "OCR failed; try pdf_to_images to inspect this page visually."
                    entry["method"] = "text_fallback"

    combined_sections = [
        f"## Page {p['page']} ({p['method']})\n\n{p['text']}" for p in page_results
    ]

    output_file: str | None = None
    full_markdown = "\n\n---\n\n".join(combined_sections)
    if save_output:
        out_path = WORKSPACE_DIR / f"{pdf_path.stem}_extracted.md"
        out_path.write_text(full_markdown, encoding="utf-8")
        output_file = str(out_path.relative_to(WORKSPACE_DIR.parent)).replace("\\", "/")

    preview_limit = 16000
    truncated = len(full_markdown) > preview_limit
    return {
        "file": str(pdf_path.name),
        "total_pages": total_pages,
        "processed_pages": len(page_results),
        "mode": mode_norm,
        "output_file": output_file,
        "total_chars": len(full_markdown),
        "truncated": truncated,
        "markdown": full_markdown[:preview_limit] + ("\n\n...[truncated; read output_file for full text]" if truncated else ""),
        "pages": [
            {k: v for k, v in p.items() if k != "text"}
            for p in page_results
        ],
    }


def pdf_to_images(
    path: str,
    pages: str | None = None,
    dpi: int = 150,
    include_base64: bool = True,
) -> dict[str, Any]:
    pdf_path = safe_resolve_path(path, must_exist=True)
    out_dir = WORKSPACE_DIR / "pdf_pages" / pdf_path.stem
    result = render_pdf_pages_to_pngs(
        pdf_path,
        pages=pages,
        dpi=dpi,
        out_dir=out_dir,
        include_base64=include_base64,
    )
    return {
        "file": pdf_path.name,
        "output_dir": str(out_dir.relative_to(WORKSPACE_DIR.parent)).replace("\\", "/"),
        "total_pages": result["total_pages"],
        "images": result["images"],
    }
