from __future__ import annotations

import datetime as dt
import io
import math
import re
import sys
from collections import Counter
from pathlib import Path
from typing import Any

from docx import Document

from app.config import DATA_DIR, SOP_DIR, ensure_directories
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
        self._chunk_by_pos: dict[tuple[str, int], dict[str, Any]] = {}
        self._cloud_docs: dict[str, dict[str, Any]] = {}

    def _collect_doc_files(self) -> list[Path]:
        ensure_directories()
        candidates: list[Path] = []
        # 1. Thư mục tài liệu cục bộ (data/sops)
        for p in sorted(self.sop_dir.iterdir(), key=lambda x: x.name.lower()):
            if p.is_file() and not p.name.startswith("~$") and p.suffix.lower() in SUPPORTED_DOC_EXTS:
                candidates.append(p)
        # 2. Thư mục dùng chung LAN: 04-KHO\KhoAI\DATA_BO_SUNG (hoặc bản gương Google Drive data/drive_cache/DATA_BO_SUNG khi chạy Cloud/Linux)
        try:
            use_lan_extra = (sys.platform == "win32") and SHARED_EXTRA_DOCS_DIR.exists()
            extra_dir = SHARED_EXTRA_DOCS_DIR if use_lan_extra else (DATA_DIR / "drive_cache" / "DATA_BO_SUNG")
            if extra_dir.exists():
                for p in sorted(extra_dir.rglob("*"), key=lambda x: x.name.lower()):
                    if p.is_file() and not p.name.startswith("~$") and p.suffix.lower() in SUPPORTED_DOC_EXTS:
                        candidates.append(p)
        except Exception:
            pass
        # 3. Thư mục mạng LAN: 04-KHO\HỒ SƠ ISO (hoặc bản gương Google Drive data/drive_cache/HỒ SƠ ISO khi chạy Cloud/Linux)
        try:
            use_lan_iso = (sys.platform == "win32") and SHARED_ISO_DIR.exists()
            iso_dir = SHARED_ISO_DIR if use_lan_iso else (DATA_DIR / "drive_cache" / "HỒ SƠ ISO")
            if iso_dir.exists():
                for p in sorted(iso_dir.rglob("*"), key=lambda x: x.name.lower()):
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

        # Gộp thêm các tài liệu đã nạp từ Cloud Cache (nếu chưa có trên đĩa cục bộ/LAN)
        existing_lower = {d["filename"].lower() for d in docs_meta}
        for fname, cdoc in self._cloud_docs.items():
            if fname.lower() in existing_lower:
                continue
            text = str(cdoc.get("content") or "")
            if not text.strip():
                continue
            title = str(cdoc.get("title") or self._extract_title(text, fallback=Path(fname).stem))
            sections = self._split_sections(text, doc_title=title, filename=fname)
            chunks.extend(sections)
            docs_meta.append(
                {
                    "filename": fname,
                    "ext": str(cdoc.get("ext") or Path(fname).suffix.lower()),
                    "reader": str(cdoc.get("reader") or "cloud_cache"),
                    "title": title,
                    "sections_count": len(sections),
                    "size_kb": float(cdoc.get("size_kb") or round(len(text.encode("utf-8")) / 1024, 1)),
                    "modified_at": str(cdoc.get("modified_at") or ""),
                }
            )
            existing_lower.add(fname.lower())

        self.chunks = chunks
        self.docs_meta = docs_meta
        self._file_paths = file_paths
        self._manifest = manifest
        self._recompute_index()
        return {
            "documents_count": len(docs_meta),
            "chunks_count": len(chunks),
            "documents": docs_meta,
        }

    def _recompute_index(self) -> None:
        df_counter: Counter[str] = Counter()
        total_chunks = max(1, len(self.chunks))
        for ch in self.chunks:
            unique_tokens = set(ch["tokens"])
            for tok in unique_tokens:
                df_counter[tok] += 1

        self._idf = {
            tok: math.log(1.0 + (total_chunks - freq + 0.5) / (freq + 0.5))
            for tok, freq in df_counter.items()
        }
        self._chunk_by_pos = {
            (ch["filename"], ch["chunk_idx"]): ch
            for ch in self.chunks
            if "chunk_idx" in ch
        }

    def load_cloud_docs(self, docs: list[dict[str, Any]]) -> dict[str, Any]:
        """Nạp & gộp các tài liệu SOP/ISO từ AI_CloudCache vào bộ nhớ khi máy không kết nối mạng LAN."""
        if not self.docs_meta and not self._manifest:
            self.reload()

        # Chỉ giữ lại các tài liệu local thật sự trên đĩa, sau đó nạp lại toàn bộ cloud docs mới nhất
        local_lower = {k.lower() for k in self._file_paths.keys()}
        self.chunks = [ch for ch in self.chunks if ch["filename"].lower() in local_lower]
        self.docs_meta = [d for d in self.docs_meta if d["filename"].lower() in local_lower]
        self._cloud_docs = {}

        added = 0
        for d in docs or []:
            fname = Path(str(d.get("filename") or "")).name
            content = str(d.get("content") or "")
            if not fname or not content.strip():
                continue
            self._cloud_docs[fname] = {
                "filename": fname,
                "ext": str(d.get("ext") or Path(fname).suffix.lower()),
                "reader": str(d.get("reader") or "cloud_cache"),
                "title": str(d.get("title") or self._extract_title(content, fallback=Path(fname).stem)),
                "size_kb": float(d.get("size_kb") or round(len(content.encode("utf-8")) / 1024, 1)),
                "modified_at": str(d.get("modified_at") or ""),
                "content": content,
            }
            if fname.lower() in local_lower:
                continue
            title = self._cloud_docs[fname]["title"]
            sections = self._split_sections(content, doc_title=title, filename=fname)
            self.chunks.extend(sections)
            self.docs_meta.append(
                {
                    "filename": fname,
                    "ext": self._cloud_docs[fname]["ext"],
                    "reader": self._cloud_docs[fname]["reader"],
                    "title": title,
                    "sections_count": len(sections),
                    "size_kb": self._cloud_docs[fname]["size_kb"],
                    "modified_at": self._cloud_docs[fname]["modified_at"],
                }
            )
            added += 1

        self.docs_meta.sort(key=lambda x: x["filename"].lower())
        self._recompute_index()
        return {
            "added_count": added,
            "documents_count": len(self.docs_meta),
            "chunks_count": len(self.chunks),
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

        # Gộp các đoạn ngắn liền kề (< 400 ký tự) trong cùng tài liệu để không bị cắt đứt giữa chừng quy trình nhiều bước
        merged: list[dict[str, Any]] = []
        for sec in sections:
            if (
                merged
                and (len(merged[-1]["content"]) < 400 or len(sec["content"]) < 400)
                and (len(merged[-1]["content"]) + len(sec["content"]) + 20) <= 1900
            ):
                prev = merged[-1]
                new_heading = (
                    prev["section_heading"]
                    if prev["section_heading"] == sec["section_heading"]
                    else f"{prev['section_heading']} | {sec['section_heading']}"
                )
                if len(new_heading) > 140:
                    new_heading = prev["section_heading"]
                combined_content = (
                    f"{prev['content']}\n\n### {sec['section_heading']}\n{sec['content']}"
                    if prev["section_heading"] != sec["section_heading"]
                    else f"{prev['content']}\n\n{sec['content']}"
                )
                full_text = f"[{doc_title} - {new_heading}]\n{combined_content}"
                tokens = tokenize_vn(full_text)
                merged[-1] = {
                    "filename": filename,
                    "doc_title": doc_title,
                    "section_heading": new_heading,
                    "content": combined_content,
                    "norm_text": strip_accents(full_text),
                    "tokens": tokens,
                    "token_counts": Counter(tokens),
                }
            else:
                merged.append(sec)

        total_sec = len(merged)
        for idx, ch in enumerate(merged):
            ch["chunk_idx"] = idx
            ch["doc_chunk_count"] = total_sec

        return merged

    def list_documents(self) -> list[dict[str, Any]]:
        if not self.docs_meta:
            self.reload()
        return self.docs_meta

    def get_document_content(self, filename: str) -> dict[str, Any]:
        safe_name = Path(filename).name
        target = self._file_paths.get(safe_name) or (self.sop_dir / safe_name)
        if target.exists():
            text = self._read_doc_text(target)
            return {
                "filename": safe_name,
                "title": self._extract_title(text, fallback=target.stem),
                "content": text,
            }
        cdoc = self._cloud_docs.get(safe_name)
        if cdoc:
            return {
                "filename": safe_name,
                "title": str(cdoc.get("title") or Path(safe_name).stem),
                "content": str(cdoc.get("content") or ""),
            }
        raise FileNotFoundError(f"Không tìm thấy tài liệu '{safe_name}'.")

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

    @staticmethod
    def _extract_code_signals(query: str) -> tuple[list[str], list[str]]:
        """Trích xuất mã T-Code/viết hoa/mã SAP (MIGO, ME23N, VL06O, A07, R09...) và mã số MVT/PO prefix (643, 671, 4500...)."""
        known_alpha_codes = {
            "migo", "miro", "mmbe", "coois", "mvt", "sow", "iso", "sop", "bom", "wbs",
            "sloc", "gr", "gi", "sto", "pr", "po", "jd",
        }
        alnum_codes: list[str] = []
        num_codes: list[str] = []
        seen_alnum: set[str] = set()
        seen_num: set[str] = set()

        for raw_tok in re.findall(r"[A-Za-z0-9][A-Za-z0-9_-]{1,12}", query):
            low = raw_tok.lower()
            has_letter = any(c.isalpha() for c in raw_tok)
            has_digit = any(c.isdigit() for c in raw_tok)

            # 1. Mã hỗn hợp chữ + số (VD: ME23N, VL06O, VL02N, MB23, ZMM07, A07, R09, Z93)
            if has_letter and has_digit and len(raw_tok) <= 10:
                if low not in seen_alnum:
                    seen_alnum.add(low)
                    alnum_codes.append(raw_tok)
            # 2. Mã viết hoa toàn bộ >= 3 ký tự (VD: MIGO, SAP, MMBE) hoặc T-code đã biết viết thường
            elif has_letter and not has_digit and (
                (raw_tok.isupper() and 2 <= len(raw_tok) <= 8) or low in known_alpha_codes
            ):
                if low not in seen_alnum:
                    seen_alnum.add(low)
                    alnum_codes.append(raw_tok)
            # 3. Mã số MVT (3 chữ số như 643, 671, 101, 261) hoặc PO prefix (4+ chữ số như 4500, 4700)
            elif raw_tok.isdigit() and 3 <= len(raw_tok) <= 10:
                if raw_tok not in seen_num:
                    seen_num.add(raw_tok)
                    num_codes.append(raw_tok)

        return alnum_codes, num_codes

    @staticmethod
    def _is_doc_list_query(q_norm: str) -> bool:
        """Nhận diện câu hỏi liệt kê các tài liệu / PDF / Word / SOP hiện có trong kho tri thức."""
        if not q_norm:
            return False
        list_triggers = (
            "tai lieu nao", "nhung tai lieu", "danh sach tai lieu", "tat ca tai lieu",
            "bao nhieu tai lieu", "tai lieu hien co", "kho tai lieu", "co tai lieu",
            "file nao", "nhung file", "danh sach file", "bao nhieu file",
            "pdf nao", "nhung pdf", "danh sach pdf", "file pdf",
            "word nao", "file word", "sop nao", "danh sach sop", "quy trinh nao",
            "co nhung quy trinh", "huong dan nao", "co ban huong dan",
            "list doc", "available doc", "what doc",
        )
        return any(trig in q_norm for trig in list_triggers)

    def _build_docs_list_payload(self) -> list[dict[str, Any]]:
        return [
            {
                "filename": d["filename"],
                "title": d["title"],
                "ext": d.get("ext", ""),
                "sections_count": d.get("sections_count", 0),
            }
            for d in self.docs_meta
        ]

    def search(self, query: str, top_k: int = 4) -> dict[str, Any]:
        """Tìm kiếm BM25 + khớp cụm từ không dấu + tăng điểm T-Code/MVT + ngữ cảnh mục liền kề trên kho tài liệu SOP."""
        if not self.chunks:
            self.reload()

        q_norm = strip_accents(query)
        q_tokens = tokenize_vn(query)
        wants_doc_list = self._is_doc_list_query(q_norm)

        if not q_tokens:
            out: dict[str, Any] = {
                "query": query,
                "total_sop_docs": len(self.docs_meta),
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
            if wants_doc_list or not out["results"]:
                out["total_docs_list"] = self._build_docs_list_payload()
            return out

        alnum_codes, num_codes = self._extract_code_signals(query)
        alnum_patterns = [(c, re.compile(rf"(?<![A-Za-z0-9]){re.escape(c)}(?![A-Za-z0-9])", re.IGNORECASE)) for c in alnum_codes]
        num_patterns = [(c, re.compile(rf"(?<![0-9]){re.escape(c)}(?![0-9])")) for c in num_codes]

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
            heading_title_norm = strip_accents(ch["section_heading"] + " " + ch["doc_title"] + " " + ch["filename"])
            for i in range(len(q_tokens) - 1):
                bigram = f"{q_tokens[i]} {q_tokens[i + 1]}"
                if bigram in ch["norm_text"]:
                    score += 1.2
                if bigram in heading_title_norm:
                    score += 1.8

            if q_norm and len(q_norm) >= 4 and q_norm in ch["norm_text"]:
                score += 2.5

            # Tăng điểm mạnh cho khớp chính xác SAP T-Code / mã viết hoa / mã MVT / PO prefix
            raw_head = f"{ch['doc_title']} {ch['section_heading']} {ch['filename']}"
            raw_content = ch["content"]
            for _code, pat in alnum_patterns:
                if pat.search(raw_head):
                    score += 6.0
                hits = pat.findall(raw_content)
                if hits:
                    score += 4.5 + 0.5 * min(len(hits) - 1, 3)

            for _ncode, pat in num_patterns:
                if pat.search(raw_head):
                    score += 4.5
                hits = pat.findall(raw_content)
                if hits:
                    score += 3.5 + 0.4 * min(len(hits) - 1, 3)

            if score > 0:
                scored.append((score, ch))

        scored.sort(key=lambda x: x[0], reverse=True)
        selected_pairs = scored[: max(1, top_k)]
        selected_keys = {(ch["filename"], ch.get("chunk_idx", -1)) for _, ch in selected_pairs}

        top_results: list[dict[str, Any]] = []
        for sc, ch in selected_pairs:
            fname = ch["filename"]
            cidx = ch.get("chunk_idx")
            item: dict[str, Any] = {
                "filename": fname,
                "doc_title": ch["doc_title"],
                "section_heading": ch["section_heading"],
                "content": ch["content"],
                "score": round(sc, 3),
            }
            # Đính kèm gợi ý mục liền kề (prev/next) cho tài liệu nhiều phần để AI không bị đứt mạch quy trình
            if isinstance(cidx, int) and ch.get("doc_chunk_count", 1) > 1:
                prev_ch = self._chunk_by_pos.get((fname, cidx - 1))
                next_ch = self._chunk_by_pos.get((fname, cidx + 1))
                neighbors: dict[str, str] = {}
                if prev_ch:
                    neighbors["prev_section"] = prev_ch["section_heading"]
                if next_ch:
                    neighbors["next_section"] = next_ch["section_heading"]
                    # Nếu đoạn hiện tại ngắn (< 500 ký tự) và đoạn kế tiếp chưa nằm trong top_results, nối thêm phần mở đầu đoạn kế tiếp
                    if len(ch["content"]) < 500 and (fname, cidx + 1) not in selected_keys:
                        next_preview = next_ch["content"][:450].strip()
                        if next_preview:
                            item["next_section_preview"] = f"[{next_ch['section_heading']}]\n{next_preview}"
                if neighbors:
                    item["neighbor_headings"] = neighbors
            top_results.append(item)

        result_payload: dict[str, Any] = {
            "query": query,
            "total_sop_docs": len(self.docs_meta),
            "results": top_results,
        }
        if wants_doc_list or not top_results:
            result_payload["total_docs_list"] = self._build_docs_list_payload()
        return result_payload
