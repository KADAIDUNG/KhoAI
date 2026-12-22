from __future__ import annotations

import csv
import datetime as dt
import io
import json
import re
from pathlib import Path
from typing import Any

import httpx

from app.config import DATA_DIR, ensure_directories
from app.memory_engine import DEFAULT_MEMORY_SHEET_ID, DEFAULT_MEMORY_WEBAPP_URL, MEMORY_SHEET_TAB
from app.text_utils import strip_accents

BAO_CAO_PHU_KHO_PATH = DATA_DIR / "bao_cao_phu_kho.json"
VN_TZ = dt.timezone(dt.timedelta(hours=7))

# Alias phổ biến anh Phạm Tài hay viết tắt trên nhóm Zalo KHO DD SHIPYARD
KNOWN_SHORT_ALIASES: dict[str, tuple[str, str]] = {
    "th anh": ("600588", "ĐỖ NGỌC THẾ ANH"),
    "the anh": ("600588", "ĐỖ NGỌC THẾ ANH"),
    "khang": ("601465", "PHAN VĂN KHANG"),
    "hung": ("600007", "TRẦN VĂN HÙNG"),
    "hieu": ("600024", "NGUYỄN NGỌC HIẾU"),
    "dan": ("600395", "NGUYỄN VĂN DẰN"),
    "giang": ("600997", "HOÀNG THANH GIANG"),
    "duc": ("600829", "ĐỖ MINH ĐỨC"),
    "giau": ("600148", "HỒ TIẾN GIÀU"),
    "nho": ("600025", "LÊ NHỚ"),
    "phong": ("600238", "LÊ THANH PHONG"),
    "tai": ("600022", "PHẠM QUỐC TÀI"),
    "thi": ("", "Nguyễn Trường Thi"),
}

ABSENT_PREFIX_RE = re.compile(
    r"^(?:nghi|vang|phep|off)\b.*$",
    flags=re.IGNORECASE,
)


def _today_vn_iso() -> str:
    return dt.datetime.now(VN_TZ).strftime("%Y-%m-%d")


def _extract_report_date(raw_text: str, default_date: str | None = None) -> tuple[str, str]:
    """Trích ngày đầu tin nhắn (VD '22/12' -> '2026-12-22') và trả về (ngay_iso, cleaned_text)."""
    now_vn = dt.datetime.now(VN_TZ)
    text = (raw_text or "").strip()
    m = re.match(r"^(?:ng[aà]y\s*)?(\d{1,2})[/.-](\d{1,2})(?:[/.-](\d{2,4}))?\s*[:\-]?\s*", text, flags=re.IGNORECASE)
    if m:
        dd, mm = int(m.group(1)), int(m.group(2))
        yy = int(m.group(3)) if m.group(3) else now_vn.year
        if yy < 100:
            yy += 2000
        try:
            iso = dt.date(yy, mm, dd).strftime("%Y-%m-%d")
            return iso, text[m.end() :].strip()
        except ValueError:
            pass
    if default_date and re.match(r"^\d{4}-\d{2}-\d{2}$", default_date.strip()):
        return default_date.strip(), text
    return now_vn.strftime("%Y-%m-%d"), text


def _build_staff_lookup(staff_rows: list[dict[str, Any]] | None) -> dict[str, tuple[str, str]]:
    """Tạo bảng tra cứu tên ngắn -> (ma_nv, ho_ten), ưu tiên nhóm truc_tiep khi trùng tên 1 chữ."""
    lookup: dict[str, tuple[str, str]] = dict(KNOWN_SHORT_ALIASES)
    if not staff_rows:
        return lookup

    # Sắp xếp: van_phong trước, truc_tiep sau để truc_tiep ghi đè ưu tiên khi trùng tên 1 chữ (VD Đức -> Đỗ Minh Đức)
    ordered = sorted(
        staff_rows,
        key=lambda r: (1 if str(r.get("nhom_cham_cong") or "") == "truc_tiep" else 0),
    )
    for r in ordered:
        ma_nv = str(r.get("ma_nv") or "").strip()
        ho_ten = str(r.get("ho_ten") or "").strip()
        if not ho_ten:
            continue
        norm_full = strip_accents(ho_ten).strip()
        toks = norm_full.split()
        lookup[norm_full] = (ma_nv, ho_ten)
        if len(toks) >= 2:
            lookup[" ".join(toks[-2:])] = (ma_nv, ho_ten)
        if toks:
            given = toks[-1]
            # Chỉ ghi đè tên 1 chữ nếu là truc_tiep hoặc chưa có trong KNOWN_SHORT_ALIASES
            if str(r.get("nhom_cham_cong") or "") == "truc_tiep" or given not in KNOWN_SHORT_ALIASES:
                lookup[given] = (ma_nv, ho_ten)
    return lookup


def _resolve_person(raw_name: str, lookup: dict[str, tuple[str, str]]) -> tuple[str, str]:
    clean = raw_name.strip(" ,.:;-")
    norm = re.sub(r"\s+", " ", strip_accents(clean)).strip()
    if norm in lookup:
        return lookup[norm]
    return ("", clean)


def _split_last_name_and_task(segment: str, lookup: dict[str, tuple[str, str]]) -> tuple[str, str]:
    """Tách tên người cuối cùng và nội dung công việc trong 1 đoạn (VD 'Th Anh nghỉ' -> ('Th Anh', 'nghỉ'))."""
    seg = segment.strip()
    words = seg.split()
    if not words:
        return ("", "")

    # Thử khớp 3 từ -> 2 từ -> 1 từ dài nhất trong lookup
    for k in (3, 2, 1):
        if len(words) > k:
            cand = " ".join(words[:k])
            cand_norm = strip_accents(cand).strip()
            if cand_norm in lookup:
                return (cand, " ".join(words[k:]).strip())

    # Fallback: nếu không có trong lookup, kiểm tra mẫu "<1 từ tên viết hoa> <phần việc>"
    if len(words) >= 2:
        return (words[0], " ".join(words[1:]).strip())
    return (seg, "")


def looks_like_phu_kho_report(raw_text: str) -> bool:
    """Nhận diện nhanh tin nhắn có dạng báo cáo phân công/nghỉ sáng phụ kho."""
    text = (raw_text or "").strip()
    if len(text) < 10:
        return False
    norm = strip_accents(text)
    has_date = bool(re.match(r"^(?:ngay\s*)?\d{1,2}[/.-]\d{1,2}", norm))
    known_names_hit = sum(
        1
        for nm in ("khang", "hung", "th anh", "the anh", "hieu", "dan", "giang", "duc", "giau", "nho", "phong")
        if re.search(rf"(?<![a-z0-9]){re.escape(nm)}(?![a-z0-9])", norm)
    )
    has_work_cue = any(
        k in norm
        for k in ("nghi", "lai xe nang", "soan", "cap thep", "ve sinh", "phu kho", "xep kho", "boc xep", "ha hang", "nhan hang")
    )
    return (known_names_hit >= 2 and has_work_cue) or (has_date and known_names_hit >= 1 and has_work_cue)


def parse_phu_kho_report(
    raw_text: str,
    default_date: str | None = None,
    staff_rows: list[dict[str, Any]] | None = None,
    nguoi_bao_cao: str = "Phạm Quốc Tài",
    nguon: str = "Zalo KHO DD SHIPYARD",
) -> dict[str, Any]:
    """Bóc tách tin nhắn báo cáo sáng Phụ kho thành danh sách bản ghi chuẩn hóa."""
    ngay_iso, body = _extract_report_date(raw_text, default_date=default_date)
    lookup = _build_staff_lookup(staff_rows)

    records: list[dict[str, Any]] = []
    lines = [ln.strip() for ln in body.splitlines() if ln.strip()]

    for line in lines:
        # Bỏ qua các dòng tiêu đề chung chung nếu có (VD "Báo cáo phụ kho sáng:")
        ln_norm = strip_accents(line)
        if ln_norm in ("bao cao phu kho", "bao cao sang", "bao cao"):
            continue
        # Nếu dòng vẫn lặp lại ngày ở đầu thì cắt bỏ
        line = re.sub(r"^(?:ng[aà]y\s*)?\d{1,2}[/.-]\d{1,2}(?:[/.-]\d{2,4})?\s*[:\-]?\s*", "", line, flags=re.IGNORECASE).strip()
        if not line:
            continue

        # Tách các tên đứng trước dấu phẩy (VD "Giang , Đức , Giàu nhận hạ soạn cấp thép")
        comma_parts = [p.strip() for p in re.split(r"[,;]+", line) if p.strip()]
        if not comma_parts:
            continue

        last_seg = comma_parts[-1]
        last_name, task_text = _split_last_name_and_task(last_seg, lookup)
        names_raw = comma_parts[:-1] + ([last_name] if last_name else [])

        if not names_raw or not task_text:
            continue

        task_norm = strip_accents(task_text).strip()
        if ABSENT_PREFIX_RE.match(task_norm):
            trang_thai = "Nghỉ"
            cong_viec = "Nghỉ" if task_norm == "nghi" else task_text.strip()
        else:
            trang_thai = "Đi làm"
            cong_viec = task_text.strip()

        for nm_raw in names_raw:
            nm_clean = nm_raw.strip(" ,.:;-")
            if not nm_clean:
                continue
            ma_nv, ho_ten = _resolve_person(nm_clean, lookup)
            records.append(
                {
                    "ngay": ngay_iso,
                    "ma_nv": ma_nv,
                    "ho_ten": ho_ten,
                    "ten_goc": nm_clean,
                    "trang_thai": trang_thai,
                    "cong_viec": cong_viec,
                    "nguoi_bao_cao": nguoi_bao_cao,
                    "nguon": nguon,
                    "raw_text": raw_text.strip(),
                }
            )

    so_nghi = sum(1 for r in records if r["trang_thai"] == "Nghỉ")
    so_di_lam = sum(1 for r in records if r["trang_thai"] == "Đi làm")
    return {
        "ok": bool(records),
        "ngay": ngay_iso,
        "nguoi_bao_cao": nguoi_bao_cao,
        "nguon": nguon,
        "total_records": len(records),
        "so_nghi": so_nghi,
        "so_di_lam": so_di_lam,
        "records": records,
    }


def _load_local_reports() -> dict[str, dict[str, Any]]:
    ensure_directories()
    if not BAO_CAO_PHU_KHO_PATH.exists():
        return {}
    try:
        data = json.loads(BAO_CAO_PHU_KHO_PATH.read_text(encoding="utf-8"))
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def _save_local_reports(store: dict[str, dict[str, Any]]) -> None:
    ensure_directories()
    BAO_CAO_PHU_KHO_PATH.write_text(
        json.dumps(store, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )


def push_phu_kho_report_to_cloud(parsed: dict[str, Any]) -> dict[str, Any]:
    """Đẩy báo cáo ngày lên tab AI_TriThuc (Phan_Loai = 'BaoCao_PhuKho') để mọi máy & Render Cloud tự đồng bộ."""
    ngay = str(parsed.get("ngay") or "").strip()
    if not ngay or not parsed.get("records"):
        return {"ok": False, "error": "empty_report"}

    compact_payload = {
        "ngay": ngay,
        "nguoi_bao_cao": parsed.get("nguoi_bao_cao", "Phạm Quốc Tài"),
        "nguon": parsed.get("nguon", "Zalo KHO DD SHIPYARD"),
        "records": [
            {
                "ma_nv": r.get("ma_nv", ""),
                "ho_ten": r.get("ho_ten", ""),
                "ten_goc": r.get("ten_goc", ""),
                "trang_thai": r.get("trang_thai", ""),
                "cong_viec": r.get("cong_viec", ""),
            }
            for r in parsed["records"]
        ],
    }
    body = {
        "action": "upsert_memory",
        "id": f"BCPK-{ngay}",
        "thoi_gian": dt.datetime.now(VN_TZ).strftime("%Y-%m-%d %H:%M:%S"),
        "phan_loai": "BaoCao_PhuKho",
        "tu_khoa": f"bao cao phu kho {ngay}",
        "noi_dung": json.dumps(compact_payload, ensure_ascii=False, separators=(",", ":")),
        "nguon": str(parsed.get("nguon") or "Zalo KHO DD SHIPYARD"),
        "trang_thai": "Đang áp dụng",
    }
    try:
        with httpx.Client(timeout=18.0, follow_redirects=True) as client:
            resp = client.post(DEFAULT_MEMORY_WEBAPP_URL, json=body)
            resp.raise_for_status()
            try:
                return resp.json()
            except Exception:
                return {"ok": True, "raw": resp.text[:200]}
    except Exception as exc:
        return {"ok": False, "error": str(exc)}


def pull_phu_kho_reports_from_cloud() -> dict[str, dict[str, Any]]:
    """Tải toàn bộ các dòng Phan_Loai = 'BaoCao_PhuKho' từ tab AI_TriThuc về dict theo ngày."""
    url = (
        f"https://docs.google.com/spreadsheets/d/{DEFAULT_MEMORY_SHEET_ID}"
        f"/gviz/tq?tqx=out:csv&sheet={MEMORY_SHEET_TAB}"
    )
    out: dict[str, dict[str, Any]] = {}
    try:
        with httpx.Client(timeout=12.0, follow_redirects=True) as client:
            resp = client.get(url)
            if resp.status_code != 200 or not resp.text.strip():
                return out
            rows = list(csv.reader(io.StringIO(resp.text)))
            if len(rows) < 2:
                return out
            hdrs = [strip_accents(h).strip() for h in rows[0]]
            idx_pl = next((i for i, h in enumerate(hdrs) if "phan_loai" in h or "phan loai" in h), 2)
            idx_nd = next((i for i, h in enumerate(hdrs) if "noi_dung" in h or "noi dung" in h), 4)
            idx_tt = next((i for i, h in enumerate(hdrs) if "trang_thai" in h or "trang thai" in h), 6)
            for row in rows[1:]:
                if len(row) <= max(idx_pl, idx_nd):
                    continue
                pl = str(row[idx_pl] or "").strip()
                if pl != "BaoCao_PhuKho":
                    continue
                st = strip_accents(str(row[idx_tt] if idx_tt < len(row) else "Đang áp dụng"))
                if st in {"da huy", "da xoa", "inactive", "off"}:
                    continue
                raw_json = str(row[idx_nd] or "").strip()
                if not raw_json.startswith("{"):
                    continue
                try:
                    obj = json.loads(raw_json)
                    ngay = str(obj.get("ngay") or "").strip()
                    if ngay and isinstance(obj.get("records"), list):
                        out[ngay] = obj
                except Exception:
                    continue
    except Exception:
        pass
    return out


def sync_phu_kho_reports_into_sqlite(data_engine: Any, pull_cloud: bool = True) -> dict[str, Any]:
    """Hợp nhất báo cáo phụ kho từ AI_TriThuc + local JSON vào bảng SQLite hr_bao_cao_phu_kho & view v_bao_cao_phu_kho."""
    store = _load_local_reports()
    if pull_cloud:
        cloud_map = pull_phu_kho_reports_from_cloud()
        if cloud_map:
            store.update(cloud_map)
            _save_local_reports(store)

    all_rows: list[dict[str, Any]] = []
    for ngay in sorted(store.keys()):
        day_obj = store[ngay]
        nguoi_bc = str(day_obj.get("nguoi_bao_cao") or "Phạm Quốc Tài")
        nguon = str(day_obj.get("nguon") or "Zalo KHO DD SHIPYARD")
        raw_text = str(day_obj.get("raw_text") or "")
        for r in day_obj.get("records") or []:
            all_rows.append(
                {
                    "ngay": str(r.get("ngay") or ngay),
                    "ma_nv": str(r.get("ma_nv") or ""),
                    "ho_ten": str(r.get("ho_ten") or r.get("ten_goc") or ""),
                    "ten_goc": str(r.get("ten_goc") or ""),
                    "trang_thai": str(r.get("trang_thai") or "Đi làm"),
                    "cong_viec": str(r.get("cong_viec") or ""),
                    "nguoi_bao_cao": str(r.get("nguoi_bao_cao") or nguoi_bc),
                    "nguon": str(r.get("nguon") or nguon),
                    "raw_text": str(r.get("raw_text") or raw_text),
                }
            )

    now_iso = dt.datetime.now(VN_TZ).strftime("%Y-%m-%d %H:%M:%S")
    cols = [
        ("ngay", "TEXT"),
        ("ma_nv", "TEXT"),
        ("ho_ten", "TEXT"),
        ("ten_goc", "TEXT"),
        ("trang_thai", "TEXT"),
        ("cong_viec", "TEXT"),
        ("nguoi_bao_cao", "TEXT"),
        ("nguon", "TEXT"),
        ("raw_text", "TEXT"),
    ]

    with data_engine._lock:
        conn = data_engine._connect(readonly=False)
        try:
            cur = conn.cursor()
            cur.execute(
                """
                CREATE TABLE IF NOT EXISTS _catalog_tables (
                    table_name TEXT PRIMARY KEY,
                    sheet_name TEXT NOT NULL,
                    source_file TEXT NOT NULL,
                    row_count INTEGER NOT NULL,
                    columns_json TEXT NOT NULL,
                    synced_at TEXT NOT NULL
                )
                """
            )
            cur.execute('DROP TABLE IF EXISTS "hr_bao_cao_phu_kho"')
            col_defs = ['"_row_id" INTEGER PRIMARY KEY AUTOINCREMENT'] + [f'"{c}" {t}' for c, t in cols] + ['"_search_norm" TEXT']
            cur.execute(f'CREATE TABLE "hr_bao_cao_phu_kho" ({", ".join(col_defs)})')

            if all_rows:
                col_names = [c for c, _ in cols] + ["_search_norm"]
                ph = ", ".join(["?"] * len(col_names))
                col_sql = ", ".join(f'"{c}"' for c in col_names)
                batch = []
                for r in all_rows:
                    vals = [r.get(c, "") for c, _ in cols]
                    s_norm = strip_accents(" ".join(str(v) for v in vals[:7] if v))
                    vals.append(s_norm)
                    batch.append(tuple(vals))
                cur.executemany(f'INSERT INTO "hr_bao_cao_phu_kho" ({col_sql}) VALUES ({ph})', batch)

            cols_meta = [{"name": c, "type": t} for c, t in cols]
            cur.execute(
                """
                INSERT OR REPLACE INTO _catalog_tables
                (table_name, sheet_name, source_file, row_count, columns_json, synced_at)
                VALUES (?, ?, ?, ?, ?, ?)
                """,
                (
                    "hr_bao_cao_phu_kho",
                    "Báo cáo sáng Phụ kho (Zalo KHO DD SHIPYARD)",
                    "Zalo KHO DD SHIPYARD — Phạm Quốc Tài (AI_TriThuc)",
                    len(all_rows),
                    json.dumps(cols_meta, ensure_ascii=False),
                    now_iso,
                ),
            )
            conn.commit()
            data_engine._catalog_cache = None
            data_engine.ensure_semantic_views(conn)
            conn.commit()
        finally:
            conn.close()

    return {
        "ok": True,
        "days_count": len(store),
        "total_records": len(all_rows),
        "latest_date": max(store.keys()) if store else "",
    }


def ingest_phu_kho_report(
    data_engine: Any,
    raw_text: str,
    default_date: str | None = None,
    nguoi_bao_cao: str = "Phạm Quốc Tài",
    nguon: str = "Zalo KHO DD SHIPYARD",
    push_cloud: bool = True,
) -> dict[str, Any]:
    """Bóc tách + lưu local JSON + đẩy AI_TriThuc + nạp SQLite hr_bao_cao_phu_kho / v_bao_cao_phu_kho."""
    staff_rows: list[dict[str, Any]] = []
    try:
        conn = data_engine._connect(readonly=True)
        try:
            if conn.execute("SELECT 1 FROM sqlite_master WHERE type='table' AND name='hr_nhan_su'").fetchone():
                staff_rows = [dict(r) for r in conn.execute('SELECT ma_nv, ho_ten, nhom_cham_cong, vi_tri FROM "hr_nhan_su"').fetchall()]
        finally:
            conn.close()
    except Exception:
        pass

    parsed = parse_phu_kho_report(
        raw_text=raw_text,
        default_date=default_date,
        staff_rows=staff_rows,
        nguoi_bao_cao=nguoi_bao_cao,
        nguon=nguon,
    )
    if not parsed.get("ok"):
        return parsed

    store = _load_local_reports()
    store[parsed["ngay"]] = {
        "ngay": parsed["ngay"],
        "nguoi_bao_cao": parsed["nguoi_bao_cao"],
        "nguon": parsed["nguon"],
        "raw_text": raw_text.strip(),
        "records": parsed["records"],
    }
    _save_local_reports(store)

    cloud_res: dict[str, Any] = {}
    if push_cloud:
        cloud_res = push_phu_kho_report_to_cloud(parsed)

    sql_res = sync_phu_kho_reports_into_sqlite(data_engine, pull_cloud=False)
    parsed["cloud_sync"] = cloud_res
    parsed["sqlite_sync"] = sql_res
    return parsed
