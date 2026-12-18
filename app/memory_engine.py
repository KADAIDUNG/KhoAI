from __future__ import annotations

import csv
import datetime as dt
import io
import json
import re
import threading
from pathlib import Path
from typing import Any

import httpx

from app.config import DATA_DIR, GOOGLE_SHEETS_CONFIG_PATH, ensure_directories
from app.text_utils import sanitize_identifier, strip_accents, tokenize_vn

MEMORY_FILE_PATH = DATA_DIR / "ai_memory.json"
MEMORY_SHEET_TAB = "AI_TriThuc"
DEFAULT_MEMORY_SHEET_ID = "1fh4bX6T4WcnQgslo38q4rEo4s0VYGKj2R1T3gZkkeOc"
DEFAULT_MEMORY_WEBAPP_URL = "https://script.google.com/macros/s/AKfycbwW5EwjhPfL24mSjK4k8jSessvKVuBdyZuduFhukbGtApLYnRjOe9GOPC7eczP-75Qm/exec"

# Các mẫu nhận diện câu người dùng dạy/nhắc AI ghi nhớ trực tiếp
EXPLICIT_REMEMBER_PATTERNS = (
    r"^(?:hay\s+)?(?:ghi\s+nho|nho\s+giup|nho\s+dum|nho\s+nhe|nho\s+rang|luu\s+y|ghi\s+lai|hoc\s+cai\s+nay|hoc\s+giup|tu\s+gio|tu\s+nay)\b[:,\-\s]*(.+)$",
    r"(?:ghi\s+nho|nho\s+giup\s+toi|luu\s+vao\s+sheet|nho\s+vao\s+sheet)\b[:,\-\s]*(.+)$",
)

# Các mẫu nhận diện người dùng đang sửa sai hoặc bổ sung quy tắc kho trong lúc trò chuyện
IMPLICIT_TEACH_SIGNALS = (
    "sai roi",
    "khong dung",
    "nham roi",
    "that ra la",
    "thuc te la",
    "chinh xac la",
    "quy dinh la",
    "quy tac la",
    "quy dinh cua kho",
    "luu y la",
    "viet tat cua",
    "la viet tat",
    "co nghia la",
    "chi xuat khi",
    "bat buoc phai",
    "phu trach kho",
    "quan ly kho la",
)

CATEGORY_RULES: list[tuple[str, tuple[str, ...]]] = [
    ("Sửa sai AI", ("sai roi", "nham roi", "khong dung", "chinh xac la", "that ra la")),
    ("Vị trí kệ", ("vi tri", "ke ", "tang ", "bai ", "khu vuc", "o so")),
    ("Nhân sự", ("nhan su", "nhan vien", "phu trach", "thu kho", "quan ly", "sdt", "so dien thoai", "anh ", "chi ")),
    ("Định nghĩa mã", ("viet tat", "ma ", "ky hieu", "co nghia la", "du an", "sloc", "plant")),
    ("Quy tắc kho", ("quy dinh", "quy tac", "bat buoc", "chi xuat", "uu tien", "fifo", "fefo", "phe duyet", "ky duyet")),
]


def _infer_category(norm_text: str) -> str:
    for cat, kws in CATEGORY_RULES:
        if any(k in norm_text for k in kws):
            return cat
    return "Ghi chú kho"


def _extract_keywords(text: str, max_kw: int = 8) -> str:
    stop = {
        "la", "va", "cua", "cho", "khi", "thi", "neu", "trong", "tai", "tu", "gio", "nay",
        "hay", "ghi", "nho", "giup", "toi", "minh", "ban", "luu", "y", "rang", "cai", "nay",
        "kho", "phai", "duoc", "khong", "co", "cac", "nhung", "mot", "vao", "sheet", "nhe", "nha",
    }
    toks = [t for t in tokenize_vn(text) if len(t) >= 2 and t not in stop]
    seen: list[str] = []
    for t in toks:
        if t not in seen:
            seen.append(t)
        if len(seen) >= max_kw:
            break
    return ", ".join(seen)


class WarehouseMemoryEngine:
    """Bộ tự học & ghi nhớ 2 chiều giữa KhoAI (cục bộ JSON/SQLite) và tab AI_TriThuc trên Google Sheet."""

    def __init__(self, memory_path: Path = MEMORY_FILE_PATH) -> None:
        self.memory_path = memory_path
        self._lock = threading.RLock()
        self._records: list[dict[str, Any]] = []
        self._load_local()

    def _load_local(self) -> None:
        ensure_directories()
        if not self.memory_path.exists():
            self._records = []
            return
        try:
            raw = json.loads(self.memory_path.read_text(encoding="utf-8"))
            self._records = [
                r for r in raw
                if isinstance(r, dict) and str(r.get("noi_dung") or "").strip()
            ] if isinstance(raw, list) else []
        except Exception:
            self._records = []

    def _save_local(self) -> None:
        ensure_directories()
        self.memory_path.write_text(
            json.dumps(self._records, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )

    def _get_webapp_url(self) -> str:
        if GOOGLE_SHEETS_CONFIG_PATH.exists():
            try:
                items = json.loads(GOOGLE_SHEETS_CONFIG_PATH.read_text(encoding="utf-8"))
                for it in items:
                    if it.get("enabled", True) and it.get("webapp_url"):
                        return str(it["webapp_url"]).strip()
            except Exception:
                pass
        return DEFAULT_MEMORY_WEBAPP_URL

    def pull_from_google_sheet(self, sheet_id: str = DEFAULT_MEMORY_SHEET_ID, tab_name: str = MEMORY_SHEET_TAB) -> int:
        """Tải trực tiếp tab AI_TriThuc (~1KB qua Google gviz CSV) để MỌI máy trong phòng kho dùng chung 1 bộ não."""
        url = f"https://docs.google.com/spreadsheets/d/{sheet_id}/gviz/tq?tqx=out:csv&sheet={tab_name}"
        try:
            r = httpx.get(url, timeout=12.0, follow_redirects=True)
            if r.status_code != 200 or not r.text.strip():
                return 0
            reader = csv.reader(io.StringIO(r.text))
            rows_raw = list(reader)
            if len(rows_raw) < 2:
                return 0
            headers = [sanitize_identifier(h, fallback=f"col_{i}") for i, h in enumerate(rows_raw[0])]
            parsed_rows: list[dict[str, Any]] = []
            for row in rows_raw[1:]:
                if not any(str(c or "").strip() for c in row):
                    continue
                d = {headers[i]: (row[i].strip() if i < len(row) else "") for i in range(len(headers))}
                parsed_rows.append(d)
            return self.sync_from_sheet_rows(parsed_rows)
        except Exception:
            return 0

    def list_memories(self, include_inactive: bool = False) -> list[dict[str, Any]]:
        with self._lock:
            if include_inactive:
                return [dict(r) for r in self._records]
            return [
                dict(r)
                for r in self._records
                if strip_accents(str(r.get("trang_thai") or "Đang áp dụng")) not in {"da huy", "da xoa", "inactive", "off"}
            ]

    def sync_from_sheet_rows(self, rows: list[dict[str, Any]]) -> int:
        """Hợp nhất 2 chiều các dòng từ tab AI_TriThuc trên Google Sheet (do người dùng sửa/thêm tay) về bộ nhớ cục bộ."""
        if not rows:
            return 0
        with self._lock:
            by_id = {str(r.get("id", "")).strip(): r for r in self._records if r.get("id")}
            changed = 0
            for sr in rows:
                mid = str(sr.get("id") or "").strip()
                fact = str(sr.get("noi_dung_ghi_nho") or sr.get("noi_dung") or "").strip()
                if not fact:
                    continue
                if not mid:
                    mid = f"SHEET-{abs(hash(strip_accents(fact))) % 1000000:06d}"
                entry = {
                    "id": mid,
                    "thoi_gian": str(sr.get("thoi_gian") or dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
                    "phan_loai": str(sr.get("phan_loai") or _infer_category(strip_accents(fact))),
                    "tu_khoa": str(sr.get("tu_khoa") or _extract_keywords(fact)),
                    "noi_dung": fact,
                    "nguon": str(sr.get("nguon_hoi_thoai") or sr.get("nguon") or "Nhập trực tiếp trên Google Sheet"),
                    "trang_thai": str(sr.get("trang_thai") or "Đang áp dụng"),
                    "synced_to_sheet": True,
                }
                existing = by_id.get(mid)
                if existing is None:
                    self._records.append(entry)
                    by_id[mid] = entry
                    changed += 1
                elif (
                    existing.get("noi_dung") != entry["noi_dung"]
                    or existing.get("trang_thai") != entry["trang_thai"]
                    or existing.get("tu_khoa") != entry["tu_khoa"]
                ):
                    existing.update(entry)
                    changed += 1
            if changed:
                self._save_local()
            return changed

    def _find_similar(self, norm_fact: str, norm_kw_set: set[str]) -> dict[str, Any] | None:
        for r in self._records:
            if strip_accents(str(r.get("trang_thai") or "")) in {"da huy", "da xoa"}:
                continue
            old_fact = strip_accents(str(r.get("noi_dung") or ""))
            if old_fact == norm_fact:
                return r
            old_kws = set(tokenize_vn(str(r.get("tu_khoa") or "")))
            if norm_kw_set and old_kws:
                overlap = len(norm_kw_set & old_kws) / max(1, min(len(norm_kw_set), len(old_kws)))
                if overlap >= 0.8 and len(norm_kw_set & old_kws) >= 3:
                    return r
        return None

    def remember(
        self,
        fact: str,
        category: str = "",
        keywords: str = "",
        source_message: str = "",
        push_async: bool = True,
    ) -> dict[str, Any]:
        """Ghi nhớ tri thức mới vào bộ nhớ cục bộ ngay lập tức và tự động đẩy lên tab AI_TriThuc trên Google Sheet."""
        clean_fact = re.sub(r"\s+", " ", fact).strip()
        if len(clean_fact) < 5:
            return {"saved": False, "reason": "Nội dung ghi nhớ quá ngắn."}

        norm_fact = strip_accents(clean_fact)
        cat = category.strip() or _infer_category(norm_fact)
        kw = keywords.strip() or _extract_keywords(clean_fact)
        now_str = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        with self._lock:
            existing = self._find_similar(norm_fact, set(tokenize_vn(kw)))
            if existing is not None:
                existing["thoi_gian"] = now_str
                existing["phan_loai"] = cat
                existing["tu_khoa"] = kw
                existing["noi_dung"] = clean_fact
                if source_message.strip():
                    existing["nguon"] = source_message.strip()[:260]
                existing["trang_thai"] = "Đang áp dụng"
                existing["synced_to_sheet"] = False
                record = dict(existing)
                action = "updated"
            else:
                seq = len(self._records) + 1
                mid = f"MEM-{dt.datetime.now().strftime('%Y%m%d')}-{seq:03d}"
                record = {
                    "id": mid,
                    "thoi_gian": now_str,
                    "phan_loai": cat,
                    "tu_khoa": kw,
                    "noi_dung": clean_fact,
                    "nguon": (source_message.strip() or clean_fact)[:260],
                    "trang_thai": "Đang áp dụng",
                    "synced_to_sheet": False,
                }
                self._records.append(record)
                action = "created"
            self._save_local()

        sheet_sync_info: dict[str, Any] = {"queued": True}
        if push_async:
            threading.Thread(target=self._push_record_to_sheet, args=(record["id"],), daemon=True).start()
        else:
            sheet_sync_info = self._push_record_to_sheet(record["id"])

        return {
            "saved": True,
            "action": action,
            "record": record,
            "sheet_sync": sheet_sync_info,
        }

    def delete_memory(self, mem_id: str) -> dict[str, Any]:
        with self._lock:
            for r in self._records:
                if r.get("id") == mem_id:
                    r["trang_thai"] = "Đã hủy"
                    r["synced_to_sheet"] = False
                    self._save_local()
                    threading.Thread(target=self._push_record_to_sheet, args=(mem_id,), daemon=True).start()
                    return {"deleted": True, "id": mem_id}
        return {"deleted": False, "id": mem_id}

    def _push_record_to_sheet(self, mem_id: str) -> dict[str, Any]:
        webapp_url = self._get_webapp_url()
        if not webapp_url:
            return {"ok": False, "reason": "Chưa cấu hình webapp_url cho Google Sheet."}

        with self._lock:
            rec = next((r for r in self._records if r.get("id") == mem_id), None)
            if rec is None:
                return {"ok": False, "reason": "Không tìm thấy bản ghi."}
            clean_content = str(rec.get("noi_dung") or "").strip()
            if not clean_content:
                return {"ok": False, "reason": "Bỏ qua bản ghi trống nội dung."}
            payload = {
                "action": "upsert_memory",
                "sheet": MEMORY_SHEET_TAB,
                "id": rec["id"],
                "thoi_gian": rec.get("thoi_gian", ""),
                "phan_loai": rec.get("phan_loai", "Ghi chú kho"),
                "tu_khoa": rec.get("tu_khoa", ""),
                "noi_dung": clean_content,
                "nguon": rec.get("nguon", "Hội thoại KhoAI"),
                "trang_thai": rec.get("trang_thai", "Đang áp dụng"),
                "record": {
                    "ID": rec["id"],
                    "Thoi_Gian": rec.get("thoi_gian", ""),
                    "Phan_Loai": rec.get("phan_loai", "Ghi chú kho"),
                    "Tu_Khoa": rec.get("tu_khoa", ""),
                    "Noi_Dung_Ghi_Nho": clean_content,
                    "Nguon_Hoi_Thoai": rec.get("nguon", "Hội thoại KhoAI"),
                    "Trang_Thai": rec.get("trang_thai", "Đang áp dụng"),
                },
            }

        try:
            with httpx.Client(follow_redirects=True, timeout=20.0) as client:
                resp = client.post(webapp_url, json=payload)
                if resp.status_code == 200:
                    try:
                        body = resp.json()
                    except Exception:
                        body = {}
                    if body.get("ok"):
                        with self._lock:
                            for r in self._records:
                                if r.get("id") == mem_id:
                                    r["synced_to_sheet"] = True
                                    r["sync_error"] = ""
                                    break
                            self._save_local()
                        return {"ok": True, "sheet": MEMORY_SHEET_TAB, "response": body}
                    err_msg = str(body.get("error") or "Web App chưa hỗ trợ doPost(upsert_memory)")
                else:
                    err_msg = f"HTTP {resp.status_code}"
        except Exception as exc:
            err_msg = str(exc)

        with self._lock:
            for r in self._records:
                if r.get("id") == mem_id:
                    r["sync_error"] = err_msg[:180]
                    break
            self._save_local()
        return {"ok": False, "error": err_msg}

    def push_pending_to_sheet(self) -> dict[str, Any]:
        """Đẩy toàn bộ các ghi nhớ cục bộ chưa đồng bộ lên tab AI_TriThuc của Google Sheet."""
        with self._lock:
            pending_ids = [
                r["id"]
                for r in self._records
                if not r.get("synced_to_sheet") and str(r.get("noi_dung") or "").strip()
            ]
        ok_cnt = 0
        errors: list[str] = []
        for mid in pending_ids:
            res = self._push_record_to_sheet(mid)
            if res.get("ok"):
                ok_cnt += 1
            else:
                errors.append(f"{mid}: {res.get('error') or res.get('reason')}")
        return {"pending": len(pending_ids), "synced": ok_cnt, "errors": errors[:5]}

    def recall(self, query: str, top_k: int = 6) -> list[dict[str, Any]]:
        """Tìm các kiến thức đã học liên quan nhất tới câu hỏi hiện tại (< 1ms)."""
        active = self.list_memories(include_inactive=False)
        if not active:
            return []
        q_norm = strip_accents(query)
        q_tokens = set(tokenize_vn(query))
        scored: list[tuple[float, dict[str, Any]]] = []
        for r in active:
            kw_text = strip_accents(str(r.get("tu_khoa") or ""))
            fact_text = strip_accents(str(r.get("noi_dung") or ""))
            haystack_toks = set(tokenize_vn(kw_text + " " + fact_text))
            score = 0.0
            for tok in q_tokens:
                if len(tok) < 2:
                    continue
                if tok in kw_text:
                    score += 3.0
                elif tok in haystack_toks:
                    score += 1.5
            # Khớp cụm mã vật tư / mã dự án chính xác
            for code in re.findall(r"\b\d{6,10}\b", q_norm):
                if code in fact_text or code in kw_text:
                    score += 8.0
            # Quy tắc chung luôn có điểm nền nhỏ để AI không quên các nguyên tắc tổng quát
            if r.get("phan_loai") == "Quy tắc kho" and score == 0:
                score = 0.4
            if score > 0:
                scored.append((score, r))
        scored.sort(key=lambda x: (-x[0], x[1].get("thoi_gian", "")), reverse=False)
        return [r for _, r in scored[:top_k]]

    def detect_explicit_remember(self, message: str) -> str | None:
        """Nhận diện câu người dùng chủ động bảo AI ghi nhớ ('nhớ giúp tôi...', 'ghi nhớ...', 'từ giờ...')."""
        s = message.strip()
        norm = strip_accents(s)
        for pat in EXPLICIT_REMEMBER_PATTERNS:
            m = re.search(pat, norm, flags=re.IGNORECASE)
            if m:
                # Lấy phần nội dung có dấu tương ứng từ câu gốc
                idx = m.start(1)
                fact = s[idx:].strip(" :,-\n\t")
                if len(fact) >= 6:
                    return fact
        return None

    def auto_learn_from_message(self, message: str) -> dict[str, Any] | None:
        """Phát hiện tự động tri thức kho mới trong lời người dùng (sửa sai AI, bổ sung quy tắc, định nghĩa mã)."""
        s = message.strip()
        if len(s) < 12 or s.endswith("?"):
            return None
        norm = strip_accents(s)
        if any(sig in norm for sig in IMPLICIT_TEACH_SIGNALS):
            return self.remember(fact=s, source_message=s, push_async=True)
        return None
