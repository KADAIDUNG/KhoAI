from __future__ import annotations

import io
import json
import mimetypes
import threading
from pathlib import Path
from typing import Any

from docx import Document

from app.config import DATA_DIR, ensure_directories, get_settings

SUPPORTED_DOC_EXTS = {
    ".pdf",
    ".docx",
    ".pptx",
    ".md",
    ".txt",
    ".png",
    ".jpg",
    ".jpeg",
    ".webp",
    ".bmp",
}
IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".webp", ".bmp"}

OCR_CACHE_PATH = DATA_DIR / "ocr_cache.json"
_OCR_LOCK = threading.Lock()


def _load_ocr_cache() -> dict[str, str]:
    try:
        if OCR_CACHE_PATH.exists():
            data = json.loads(OCR_CACHE_PATH.read_text(encoding="utf-8"))
            if isinstance(data, dict):
                return data
    except Exception:
        pass
    return {}


def _save_ocr_cache(cache: dict[str, str]) -> None:
    try:
        ensure_directories()
        OCR_CACHE_PATH.write_text(json.dumps(cache, ensure_ascii=False, indent=2), encoding="utf-8")
    except Exception:
        pass


def _gemini_ocr_bytes(raw: bytes, mime_type: str, filename: str) -> str:
    """Dùng Gemini Vision OCR đọc chữ & bảng biểu từ PDF scan hoặc ảnh chụp chứng từ."""
    settings = get_settings()
    api_key = (settings.get("gemini_api_key") or "").strip()
    if not api_key:
        return ""
    try:
        from google import genai
        from google.genai import types

        client = genai.Client(api_key=api_key)
        prompt = (
            f"Bạn là chuyên gia số hóa chứng từ kho vận. Hãy đọc và trích xuất TOÀN BỘ nội dung chữ, "
            f"số liệu, mã vật tư, ngày tháng, tên dự án, bảng biểu, chữ ký/con dấu có trong tệp '{filename}'.\n"
            "Trình bày rõ ràng bằng tiếng Việt dạng Markdown (dùng tiêu đề ## và bảng nếu có bảng biểu), "
            "giữ nguyên chính xác mọi mã số, quy cách, số lượng và đơn vị tính."
        )
        # Dùng model Flash nhanh & tiết kiệm cho OCR
        ocr_model = settings.get("gemini_model") or "gemini-2.5-flash"
        if "pro" in ocr_model.lower():
            ocr_model = "gemini-2.5-flash"
        resp = client.models.generate_content(
            model=ocr_model,
            contents=[
                types.Part.from_bytes(data=raw, mime_type=mime_type),
                prompt,
            ],
        )
        return (getattr(resp, "text", None) or "").strip()
    except Exception:
        return ""


def _read_docx(raw: bytes) -> str:
    doc = Document(io.BytesIO(raw))
    lines: list[str] = []
    for p in doc.paragraphs:
        t = p.text.strip()
        if not t:
            continue
        style_name = (p.style.name if p.style else "") or ""
        if style_name.lower().startswith("heading"):
            lines.append(f"## {t}")
        else:
            lines.append(t)
    for table in doc.tables:
        for row in table.rows:
            seen: list[str] = []
            for c in row.cells:
                val = c.text.strip().replace("\n", " ")
                if val and (not seen or seen[-1] != val):
                    seen.append(val)
            if seen:
                lines.append(" | ".join(seen))
    return "\n".join(lines)


def _read_pptx(raw: bytes) -> str:
    from pptx import Presentation

    prs = Presentation(io.BytesIO(raw))
    lines: list[str] = []
    for idx, slide in enumerate(prs.slides, start=1):
        slide_lines: list[str] = []
        for shape in slide.shapes:
            if getattr(shape, "has_text_frame", False) and shape.text_frame:
                txt = shape.text_frame.text.strip()
                if txt:
                    slide_lines.append(txt)
            if getattr(shape, "has_table", False) and shape.table:
                for row in shape.table.rows:
                    cells = [c.text.strip().replace("\n", " ") for c in row.cells if c.text.strip()]
                    if cells:
                        slide_lines.append(" | ".join(cells))
        if slide_lines:
            lines.append(f"## Slide {idx}")
            lines.extend(slide_lines)
    return "\n".join(lines)


def _read_pdf(raw: bytes, filename: str, cache_key: str, allow_ocr: bool) -> tuple[str, str]:
    from pypdf import PdfReader

    reader = PdfReader(io.BytesIO(raw))
    pages_text: list[str] = []
    total_chars = 0
    for idx, page in enumerate(reader.pages, start=1):
        try:
            txt = (page.extract_text() or "").strip()
        except Exception:
            txt = ""
        if txt:
            total_chars += len(txt)
            pages_text.append(f"## Trang {idx}\n{txt}")

    # Nếu PDF có chữ sẵn (không phải bản scan) -> trả về ngay
    if total_chars >= 40:
        return "\n\n".join(pages_text), "pypdf"

    # PDF dạng scan (ít hoặc không có text layer) -> dùng Gemini Vision OCR + cache
    if allow_ocr and len(raw) <= 15 * 1024 * 1024:
        with _OCR_LOCK:
            cache = _load_ocr_cache()
            if cache_key in cache:
                return cache[cache_key], "ocr_cache"
        ocr_text = _gemini_ocr_bytes(raw, "application/pdf", filename)
        if ocr_text:
            with _OCR_LOCK:
                cache = _load_ocr_cache()
                cache[cache_key] = ocr_text
                _save_ocr_cache(cache)
            return ocr_text, "gemini_ocr"

    return "\n\n".join(pages_text), "pypdf_empty"


def _read_image(raw: bytes, ext: str, filename: str, cache_key: str, allow_ocr: bool) -> tuple[str, str]:
    if not allow_ocr or len(raw) > 10 * 1024 * 1024:
        return "", "skipped"
    with _OCR_LOCK:
        cache = _load_ocr_cache()
        if cache_key in cache:
            return cache[cache_key], "ocr_cache"
    mime_type = mimetypes.guess_type(filename)[0] or f"image/{ext.lstrip('.')}"
    if mime_type == "image/jpg":
        mime_type = "image/jpeg"
    ocr_text = _gemini_ocr_bytes(raw, mime_type, filename)
    if ocr_text:
        with _OCR_LOCK:
            cache = _load_ocr_cache()
            cache[cache_key] = ocr_text
            _save_ocr_cache(cache)
        return ocr_text, "gemini_ocr"
    return "", "ocr_failed"


def extract_document_text(path: Path, allow_ocr: bool = True) -> dict[str, Any]:
    """Trích xuất nội dung chữ từ mọi loại tài liệu: PDF, PDF scan, Word (.docx), PowerPoint (.pptx), TXT/MD, Ảnh."""
    ext = path.suffix.lower()
    if ext not in SUPPORTED_DOC_EXTS:
        return {"text": "", "method": "unsupported"}
    try:
        raw = path.read_bytes()
        stat = path.stat()
        cache_key = f"{path.name}|{stat.st_size}|{int(stat.st_mtime)}"
    except Exception:
        return {"text": "", "method": "read_error"}

    try:
        if ext == ".docx":
            return {"text": _read_docx(raw), "method": "python-docx"}
        if ext == ".pptx":
            return {"text": _read_pptx(raw), "method": "python-pptx"}
        if ext == ".pdf":
            txt, method = _read_pdf(raw, path.name, cache_key, allow_ocr=allow_ocr)
            return {"text": txt, "method": method}
        if ext in IMAGE_EXTS:
            txt, method = _read_image(raw, ext, path.name, cache_key, allow_ocr=allow_ocr)
            return {"text": txt, "method": method}
        for enc in ("utf-8-sig", "utf-8", "cp1258", "latin-1"):
            try:
                return {"text": raw.decode(enc), "method": f"text_{enc}"}
            except UnicodeDecodeError:
                continue
        return {"text": "", "method": "decode_error"}
    except Exception as exc:
        return {"text": "", "method": f"error:{exc}"}
