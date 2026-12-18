from __future__ import annotations

import datetime as dt
import io
import math
import re
from collections import Counter
from pathlib import Path
from typing import Any

from docx import Document

from app.config import SOP_DIR, ensure_directories
from app.doc_reader import SUPPORTED_DOC_EXTS, extract_document_text
from app.lan_publisher import SHARED_ISO_DIR
from app.text_utils import strip_accents, tokenize_vn

SHARED_EXTRA_DOCS_DIR = Path(r"\\172.18.100.60\working ddcvt\04-KHO\KhoAI\DATA_BO_SUNG")


class SopKnowledgeEngine:
    """Bộ quản lý và tìm kiếm ngữ nghĩa/từ khóa tiếng Việt cho mọi tài liệu kho (PDF, Word, PowerPoint, TXT/MD, Ảnh OCR)."""

    def __init__(self, sop_dir: Path = SOP_DIR) -> None:
        self.sop_dir = sop_dir
        self.chunks: list[dict[str, Any]] = []
        self.docs_meta: list[dict[str, Any]] = []
        self._idf: dict[str, float] = {}
        self._file_paths: dict[str, Path] = {}
        self._manifest: dict[str, tuple[float, int]] = {}

    def _collect_doc_files(self) -> list[Path]:
        ensure_directories()
        candidates: list[Path] = []
        # 1. Thư mục tài liệu cục bộ (data/sops)
        for p in sorted(self.sop_dir.iterdir(), key=lambda x: x.name.lower()):
            if p.is_file() and not p.name.startswith("~$") and p.suffix.lower() in SUPPORTED_DOC_EXTS:
                candidates.append(p)
        # 2. Thư mục dùng chung LAN: 04-KHO\KhoAI\DATA_BO_SUNG (mọi loại PDF/Word/PPTX/TXT/Ảnh cả phòng thả vào)
        try:
            if SHARED_EXTRA_DOCS_DIR.exists():
                for p in sorted(SHARED_EXTRA_DOCS_DIR.rglob("*"), key=lambda x: x.name.lower()):
                    if p.is_file() and not p.name.startswith("~$") and p.suffix.lower() in SUPPORTED_DOC_EXTS:
                        candidates.append(p)
        except Exception:
            pass
        # 3. Thư mục mạng LAN: 04-KHO\HỒ SƠ ISO (Zero-Lock)
        try:
            if SHARED_ISO_DIR.exists():
                for p in sorted(SHARED_ISO_DIR.rglob("*"), key=lambda x: x.name.lower()):
                    if p.is_file() and not p.name.startswith("~$") and p.suffix.lower() in SUPPORTED_DOC_EXTS:
                        candidates.append(p)
        except Exception:
            pass

        # Khử trùng theo tên file (ưu tiên bản mới nhất nếu trùng tên giữa local và LAN)
        dedup: dict[str, Path] = {}
        for p in candidates:
            key = p.name.lower()
            if key not in dedup:
                dedup[key] = p
            else:
                try:
                    if p.stat().st_mtime > dedup[key].stat().st_mtime:
                        dedup[key] = p
                except Exception:
                    pass
        return sorted(dedup.values(), key=lambda x: x.name.lower())

    def reload_if_changed(self) -> dict[str, Any]:
        """Kiểm tra nhanh xem có file PDF/Word/PPTX/Ảnh mới trong DATA_BO_SUNG hoặc SOP không; chỉ nạp lại khi có thay đổi."""
        files = self._collect_doc_files()
        new_manifest: dict[str, tuple[float, int]] = {}
        for f in files:
            try:
                st = f.stat()
                new_manifest[str(f)] = (round(st.st_mtime, 2), st.st_size)
            except Exception:
                continue
        if new_manifest == self._manifest and self.docs_meta:
            return {"changed": False, "documents_count": len(self.docs_meta)}
        res = self.reload()
        res["changed"] = True
        return res

    def reload(self) -> dict[str, Any]:
        files = self._collect_doc_files()

        chunks: list[dict[str, Any]] = []
        docs_meta: list[dict[str, Any]] = []
        file_paths: dict[str, Path] = {}
        manifest: dict[str, tuple[float, int]] = {}

        for f in files:
            extracted = extract_document_text(f, allow_ocr=True)
            text = extracted.get("text", "")
            method = extracted.get("method", "")
            if not text.strip():
                continue
            title = self._extract_title(text, fallback=f.stem)
            sections = self._split_sections(text, doc_title=title, filename=f.name)
            chunks.extend(sections)
            file_paths[f.name] = f
            try:
                stat = f.stat()
                manifest[str(f)] = (round(stat.st_mtime, 2), stat.st_size)
                size_kb = round(stat.st_size / 1024, 1)
                mod_str = dt.datetime.fromtimestamp(stat.st_mtime).strftime("%Y-%m-%d %H:%M:%S")
            except Exception:
                size_kb = 0.0
                mod_str = ""
            docs_meta.append(
                {
                    "filename": f.name,
                    "ext": f.suffix.lower(),
                    "reader": method,
                    "title": title,
                    "sections_count": len(sections),
                    "size_kb": size_kb,
                    "modified_at": mod_str,
                }
            )

        # Tính trọng số IDF trên toàn bộ các đoạn quy trình
        df_counter: Counter[str] = Counter()
        total_chunks = max(1, len(chunks))
        for ch in chunks:
            unique_tokens = set(ch["tokens"])
            for tok in unique_tokens:
                df_counter[tok] += 1

        self._idf = {
            tok: math.log(1.0 + (total_chunks - freq + 0.5) / (freq + 0.5))
            for tok, freq in df_counter.items()
        }
        self.chunks = chunks
        self.docs_meta = docs_meta
        self._file_paths = file_paths
        self._manifest = manifest
        return {
            "documents_count": len(docs_meta),
            "chunks_count": len(chunks),
            "documents": docs_meta,
        }

    def _read_doc_text(self, path: Path) -> str:
        return extract_document_text(path, allow_ocr=True).get("text", "")

    def _extract_title(self, text: str, fallback: str) -> str:
        for line in text.splitlines():
            s = line.strip()
            if not s:
                continue
            if re.match(r"^#{1,3}\s*(Trang|Slide)\s+\d+\s*$", s, flags=re.IGNORECASE):
                continue
            if s.startswith("#"):
                return s.lstrip("#").strip()
            if len(s) >= 5:
                return s[:100]
        return fallback

    def _split_sections(self, text: str, doc_title: str, filename: str) -> list[dict[str, Any]]:
        lines = text.splitlines()
        sections: list[dict[str, Any]] = []
        current_heading = doc_title
        buffer: list[str] = []

        def flush() -> None:
            content = "\n".join(buffer).strip()
            if not content:
                return
            # Nếu một đoạn quá dài (> 1800 ký tự, VD: PDF/Word không có heading), chia nhỏ để BM25 tìm trúng từng phần
            parts: list[str] = []
            if len(content) <= 1800:
                parts = [content]
            else:
                cur_part: list[str] = []
                cur_len = 0
                for ln in content.splitlines():
                    if cur_len + len(ln) > 1500 and cur_part:
                        parts.append("\n".join(cur_part).strip())
                        cur_part = [ln]
                        cur_len = len(ln)
                    else:
                        cur_part.append(ln)
                        cur_len += len(ln) + 1
                if cur_part:
                    parts.append("\n".join(cur_part).strip())
            for p_idx, part in enumerate(parts, start=1):
                heading = current_heading if len(parts) == 1 else f"{current_heading} (Phần {p_idx})"
                full_text = f"[{doc_title} - {heading}]\n{part}"
                norm = strip_accents(full_text)
                tokens = tokenize_vn(full_text)
                sections.append(
                    {
                        "filename": filename,
                        "doc_title": doc_title,
                        "section_heading": heading,
                        "content": part,
                        "norm_text": norm,
                        "tokens": tokens,
                        "token_counts": Counter(tokens),
                    }
                )

        for line in lines:
            heading_match = re.match(r"^(#{1,3})\s+(.+)$", line.strip())
            if heading_match:
                if buffer:
                    flush()
                    buffer.clear()
                current_heading = heading_match.group(2).strip()
            else:
                buffer.append(line)
        if buffer:
            flush()

        return sections

    def list_documents(self) -> list[dict[str, Any]]:
        if not self.docs_meta:
            self.reload()
        return self.docs_meta

    def get_document_content(self, filename: str) -> dict[str, Any]:
        safe_name = Path(filename).name
        target = self._file_paths.get(safe_name) or (self.sop_dir / safe_name)
        if not target.exists():
            raise FileNotFoundError(f"Không tìm thấy tài liệu '{safe_name}'.")
        text = self._read_doc_text(target)
        return {
            "filename": safe_name,
            "title": self._extract_title(text, fallback=target.stem),
            "content": text,
        }

    def save_markdown_sop(self, title: str, content: str, filename: str | None = None) -> dict[str, Any]:
        ensure_directories()
        if filename:
            safe_name = Path(filename).name
            if not safe_name.endswith((".md", ".txt")):
                safe_name += ".md"
        else:
            slug = re.sub(r"[^a-z0-9]+", "_", strip_accents(title)).strip("_")[:45] or "quy_trinh_moi"
            safe_name = f"SOP_{slug}.md"

        full_md = content.strip()
        if not full_md.startswith("#"):
            full_md = f"# {title.strip()}\n\n{full_md}"

        out_path = self.sop_dir / safe_name
        out_path.write_text(full_md + "\n", encoding="utf-8")
        self.reload()
        return {"filename": safe_name, "title": title.strip()}

    def search(self, query: str, top_k: int = 4) -> dict[str, Any]:
        """Tìm kiếm BM25 + khớp cụm từ không dấu trên kho tài liệu SOP."""
        if not self.chunks:
            self.reload()

        q_norm = strip_accents(query)
        q_tokens = tokenize_vn(query)
        if not q_tokens:
            return {
                "query": query,
                "results": [
                    {
                        "filename": ch["filename"],
                        "doc_title": ch["doc_title"],
                        "section_heading": ch["section_heading"],
                        "content": ch["content"],
                        "score": 1.0,
                    }
                    for ch in self.chunks[:top_k]
                ],
            }

        avg_len = sum(len(ch["tokens"]) for ch in self.chunks) / max(1, len(self.chunks))
        k1 = 1.5
        b = 0.75

        scored: list[tuple[float, dict[str, Any]]] = []
        for ch in self.chunks:
            score = 0.0
            doc_len = max(1, len(ch["tokens"]))
            t_counts: Counter[str] = ch["token_counts"]

            for tok in q_tokens:
                tf = t_counts.get(tok, 0)
                if tf > 0:
                    idf = self._idf.get(tok, 1.0)
                    denom = tf + k1 * (1.0 - b + b * (doc_len / avg_len))
                    score += idf * ((tf * (k1 + 1.0)) / denom)
                elif tok in ch["norm_text"]:
                    score += 0.45

            # Thưởng điểm nếu khớp cụm từ liền nhau trong tiêu đề hoặc nội dung
            for i in range(len(q_tokens) - 1):
                bigram = f"{q_tokens[i]} {q_tokens[i + 1]}"
                if bigram in ch["norm_text"]:
                    score += 1.2
                if bigram in strip_accents(ch["section_heading"] + " " + ch["doc_title"]):
                    score += 1.8

            if q_norm and len(q_norm) >= 4 and q_norm in ch["norm_text"]:
                score += 2.5

            if score > 0:
                scored.append((score, ch))

        scored.sort(key=lambda x: x[0], reverse=True)
        top_results = [
            {
                "filename": ch["filename"],
                "doc_title": ch["doc_title"],
                "section_heading": ch["section_heading"],
                "content": ch["content"],
                "score": round(sc, 3),
            }
            for sc, ch in scored[: max(1, top_k)]
        ]
        return {
            "query": query,
            "total_sop_docs": len(self.docs_meta),
            "results": top_results,
        }
