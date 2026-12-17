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
from app.lan_publisher import SHARED_ISO_DIR
from app.text_utils import strip_accents, tokenize_vn


class SopKnowledgeEngine:
    """Bộ quản lý và tìm kiếm ngữ nghĩa/từ khóa tiếng Việt cho tài liệu quy trình kho (SOP)."""

    def __init__(self, sop_dir: Path = SOP_DIR) -> None:
        self.sop_dir = sop_dir
        self.chunks: list[dict[str, Any]] = []
        self.docs_meta: list[dict[str, Any]] = []
        self._idf: dict[str, float] = {}

    def reload(self) -> dict[str, Any]:
        ensure_directories()
        files = sorted(
            list(self.sop_dir.glob("*.md"))
            + list(self.sop_dir.glob("*.txt"))
            + list(self.sop_dir.glob("*.docx")),
            key=lambda p: p.name.lower(),
        )
        # Tự động đọc thêm tài liệu quy trình (.docx/.md/.txt) từ thư mục mạng LAN 04-KHO\HỒ SƠ ISO (Zero-Lock)
        try:
            if SHARED_ISO_DIR.exists():
                for ext in ("*.md", "*.txt", "*.docx"):
                    files.extend(sorted(SHARED_ISO_DIR.rglob(ext), key=lambda p: p.name.lower()))
        except Exception:
            pass
        files = [f for f in files if f.is_file() and not f.name.startswith("~$")]

        chunks: list[dict[str, Any]] = []
        docs_meta: list[dict[str, Any]] = []

        for f in files:
            text = self._read_doc_text(f)
            if not text.strip():
                continue
            title = self._extract_title(text, fallback=f.stem)
            sections = self._split_sections(text, doc_title=title, filename=f.name)
            chunks.extend(sections)
            stat = f.stat()
            docs_meta.append(
                {
                    "filename": f.name,
                    "title": title,
                    "sections_count": len(sections),
                    "size_kb": round(stat.st_size / 1024, 1),
                    "modified_at": dt.datetime.fromtimestamp(stat.st_mtime).strftime("%Y-%m-%d %H:%M:%S"),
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
        return {
            "documents_count": len(docs_meta),
            "chunks_count": len(chunks),
            "documents": docs_meta,
        }

    def _read_doc_text(self, path: Path) -> str:
        ext = path.suffix.lower()
        raw = path.read_bytes()
        if ext == ".docx":
            doc = Document(io.BytesIO(raw))
            lines = [p.text for p in doc.paragraphs if p.text.strip()]
            # Đọc cả bảng biểu trong file Word nếu có
            for table in doc.tables:
                for row in table.rows:
                    cells = [c.text.strip() for c in row.cells if c.text.strip()]
                    if cells:
                        lines.append(" | ".join(cells))
            return "\n".join(lines)

        for enc in ("utf-8-sig", "utf-8", "cp1258", "latin-1"):
            try:
                return raw.decode(enc)
            except UnicodeDecodeError:
                continue
        return ""

    def _extract_title(self, text: str, fallback: str) -> str:
        for line in text.splitlines():
            s = line.strip()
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
            full_text = f"[{doc_title} - {current_heading}]\n{content}"
            norm = strip_accents(full_text)
            tokens = tokenize_vn(full_text)
            sections.append(
                {
                    "filename": filename,
                    "doc_title": doc_title,
                    "section_heading": current_heading,
                    "content": content,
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
        target = self.sop_dir / safe_name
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
