from __future__ import annotations

import re
import unicodedata


def strip_accents(text: str) -> str:
    """Chuyển chuỗi tiếng Việt có dấu thành không dấu chữ thường để tìm kiếm chính xác."""
    if not text:
        return ""
    s = str(text).replace("đ", "d").replace("Đ", "D")
    s = unicodedata.normalize("NFD", s)
    s = "".join(ch for ch in s if unicodedata.category(ch) != "Mn")
    return s.lower().strip()


def sanitize_identifier(name: str, fallback: str = "col") -> str:
    """Chuẩn hóa tên Sheet hoặc tên Cột Excel thành tên bảng/cột SQLite an toàn."""
    clean = strip_accents(name)
    clean = re.sub(r"[^a-z0-9]+", "_", clean).strip("_")
    if not clean:
        clean = fallback
    if clean[0].isdigit():
        clean = f"t_{clean}"
    return clean


def tokenize_vn(text: str) -> list[str]:
    """Tách từ khóa tìm kiếm tiếng Việt (không dấu) dài từ 2 ký tự trở lên."""
    norm = strip_accents(text)
    tokens = re.findall(r"[a-z0-9_/-]+", norm)
    stopwords = {
        "la", "va", "cua", "cho", "co", "khong", "trong", "nhung", "cac",
        "bao", "nhieu", "nao", "gi", "toi", "xem", "hoi", "ve", "o", "tai",
        "theo", "tu", "den", "voi", "duoc", "dang", "da", "se", "nay", "do",
    }
    filtered = [t for t in tokens if len(t) >= 2 and t not in stopwords]
    return filtered or [t for t in tokens if len(t) >= 1]
