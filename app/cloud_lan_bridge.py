from __future__ import annotations

import base64
import csv
import datetime as dt
import gzip
import hashlib
import io
import json
import threading
from typing import Any

import httpx

from app.text_utils import strip_accents

CONTROL_SHEET_ID = "1fh4bX6T4WcnQgslo38q4rEo4s0VYGKj2R1T3gZkkeOc"
CLOUD_CACHE_TAB = "AI_CloudCache"
WEBAPP_URL = (
    "https://script.google.com/macros/s/"
    "AKfycbwW5EwjhPfL24mSjK4k8jSessvKVuBdyZuduFhukbGtApLYnRjOe9GOPC7eczP-75Qm/exec"
)
CHUNK_SIZE = 38000

_bridge_lock = threading.Lock()
_last_pushed_hash: str = ""
_last_pulled_hash: str = ""


def _quote_ident(name: str) -> str:
    return '"' + str(name).replace('"', '""') + '"'


def build_lan_snapshot(data_engine: Any, sop_engine: Any) -> dict[str, Any]:
    """Đóng gói toàn bộ các bảng LAN (`lan_*`) từ SQLite và toàn bộ tài liệu SOP/ISO thành snapshot dict."""
    tables_payload: list[dict[str, Any]] = []

    conn = data_engine._connect(readonly=True)
    try:
        cur = conn.cursor()
        has_catalog = cur.execute(
            "SELECT 1 FROM sqlite_master WHERE type='table' AND name='_catalog_tables'"
        ).fetchone()
        if has_catalog:
            cat_rows = cur.execute(
                """
                SELECT table_name, sheet_name, source_file, row_count, columns_json, synced_at
                FROM _catalog_tables
                WHERE table_name LIKE 'lan_%' OR table_name LIKE 'hr_%' OR table_name LIKE 'kh_%' OR table_name LIKE 'pr_%' OR table_name LIKE 'pkl_%'
                ORDER BY table_name
                """
            ).fetchall()
            for r in cat_rows:
                tname = str(r[0])
                exists = cur.execute(
                    "SELECT 1 FROM sqlite_master WHERE type='table' AND name=?",
                    (tname,),
                ).fetchone()
                if not exists:
                    continue
                pragma_rows = cur.execute(f"PRAGMA table_info({_quote_ident(tname)})").fetchall()
                col_defs = [[str(p[1]), str(p[2] or "TEXT")] for p in pragma_rows]
                if not col_defs:
                    continue
                # Tối ưu dung lượng AI_CloudCache cho pkl_* (11,000+ dòng): bỏ _search_norm khi đẩy, tự tái tạo lúc restore
                if tname.startswith("pkl_"):
                    col_defs = [c for c in col_defs if c[0] != "_search_norm"]
                col_names = [c[0] for c in col_defs]
                select_cols = ", ".join(_quote_ident(c) for c in col_names)
                data_rows = cur.execute(f"SELECT {select_cols} FROM {_quote_ident(tname)}").fetchall()
                tables_payload.append(
                    {
                        "table_name": tname,
                        "sheet_name": str(r[1]),
                        "source_file": str(r[2]),
                        "row_count": int(r[3]),
                        "columns_json": str(r[4]),
                        "synced_at": str(r[5]),
                        "col_defs": col_defs,
                        "rows": [list(dr) for dr in data_rows],
                    }
                )
    finally:
        conn.close()

    docs_payload: list[dict[str, Any]] = []
    docs_meta = sop_engine.docs_meta or sop_engine.list_documents()
    for d in docs_meta:
        fname = str(d.get("filename") or "").strip()
        if not fname:
            continue
        try:
            doc_obj = sop_engine.get_document_content(fname)
            content = str(doc_obj.get("content") or "")
        except Exception:
            continue
        if not content.strip():
            continue
        docs_payload.append(
            {
                "filename": fname,
                "ext": str(d.get("ext") or ""),
                "reader": str(d.get("reader") or "cloud_cache"),
                "title": str(d.get("title") or doc_obj.get("title") or fname),
                "size_kb": float(d.get("size_kb") or 0.0),
                "modified_at": str(d.get("modified_at") or ""),
                "content": content,
            }
        )

    return {
        "version": 1,
        "tables": tables_payload,
        "docs": docs_payload,
    }


def serialize_snapshot(snapshot: dict[str, Any]) -> tuple[str, list[str], int]:
    """Chuyển snapshot -> JSON gọn -> SHA-256 -> gzip(9) -> base64 -> chia thành các chunk 38,000 ký tự."""
    raw_bytes = json.dumps(snapshot, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
    sha = hashlib.sha256(raw_bytes).hexdigest()
    gz_bytes = gzip.compress(raw_bytes, compresslevel=9)
    b64_str = base64.b64encode(gz_bytes).decode("ascii")
    chunks = [b64_str[i : i + CHUNK_SIZE] for i in range(0, len(b64_str), CHUNK_SIZE)]
    return sha, chunks, len(gz_bytes)


def deserialize_snapshot(chunks: list[str]) -> dict[str, Any]:
    """Giải nén danh sách base64 chunks -> gzip decompress -> JSON snapshot dict."""
    b64_str = "".join(str(c or "").strip() for c in chunks)
    if not b64_str:
        raise ValueError("Cloud snapshot rỗng.")
    gz_bytes = base64.b64decode(b64_str)
    raw_bytes = gzip.decompress(gz_bytes)
    data = json.loads(raw_bytes.decode("utf-8"))
    if not isinstance(data, dict):
        raise ValueError("Định dạng cloud snapshot không hợp lệ.")
    return data


def restore_lan_snapshot(data_engine: Any, sop_engine: Any, snapshot: dict[str, Any]) -> dict[str, Any]:
    """Khôi phục các bảng `lan_*` vào SQLite + xây lại Semantic Views (`v_cham_cong_van_tay`...) + nạp tài liệu SOP/ISO."""
    tables = snapshot.get("tables") or []
    docs = snapshot.get("docs") or []
    restored_tables: list[str] = []
    views: list[str] = []

    if tables:
        with data_engine._lock:
            conn = data_engine._connect()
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

                incoming_names: set[str] = set()
                for tbl in tables:
                    tname = str(tbl.get("table_name") or "").strip()
                    if not tname.startswith(("lan_", "hr_", "kh_", "pr_", "pkl_")):
                        continue
                    col_defs = [list(c) for c in (tbl.get("col_defs") or [])]
                    rows = tbl.get("rows") or []

                    # Fallback nếu snapshot cũ chỉ có columns_json
                    if not col_defs:
                        try:
                            cols_meta = json.loads(tbl.get("columns_json") or "[]")
                            col_defs = [["_row_id", "INTEGER PRIMARY KEY"]]
                            for cm in cols_meta:
                                col_defs.append([str(cm["name"]), str(cm.get("type") or "TEXT")])
                            col_defs.append(["_search_norm", "TEXT"])
                        except Exception:
                            continue

                    need_rebuild_search_norm = tname.startswith("pkl_") and not any(c[0] == "_search_norm" for c in col_defs)
                    if need_rebuild_search_norm:
                        col_defs.append(["_search_norm", "TEXT"])

                    incoming_names.add(tname)
                    cur.execute(f"DROP TABLE IF EXISTS {_quote_ident(tname)}")
                    col_sql_parts: list[str] = []
                    for cname, ctype in col_defs:
                        ctype_clean = str(ctype or "TEXT").strip().upper()
                        if cname == "_row_id" and "PRIMARY KEY" not in ctype_clean:
                            col_sql_parts.append(f"{_quote_ident(cname)} INTEGER PRIMARY KEY")
                        else:
                            col_sql_parts.append(f"{_quote_ident(cname)} {ctype_clean}")
                    cur.execute(f"CREATE TABLE {_quote_ident(tname)} ({', '.join(col_sql_parts)})")

                    if rows:
                        placeholders = ", ".join(["?"] * len(col_defs))
                        col_list = ", ".join(_quote_ident(c[0]) for c in col_defs)
                        expected_len = len(col_defs)
                        raw_len = expected_len - 1 if need_rebuild_search_norm else expected_len
                        text_col_indices = [
                            idx_c
                            for idx_c, (cn, ct) in enumerate(col_defs[:raw_len])
                            if cn not in ("_row_id", "stt", "chieu_dai") and str(ct or "TEXT").upper() == "TEXT"
                        ]
                        norm_rows = []
                        for r in rows:
                            base = list(r[:raw_len])
                            if len(base) < raw_len:
                                base.extend([None] * (raw_len - len(base)))
                            if need_rebuild_search_norm:
                                s_norm = strip_accents(
                                    " ".join(str(base[i]) for i in text_col_indices if base[i] not in (None, ""))
                                )
                                base.append(s_norm)
                            norm_rows.append(tuple(base))
                        cur.executemany(
                            f"INSERT INTO {_quote_ident(tname)} ({col_list}) VALUES ({placeholders})",
                            norm_rows,
                        )
                    if tname == "pkl_danh_muc":
                        cur.execute('CREATE INDEX IF NOT EXISTS idx_pkl_du_an ON "pkl_danh_muc"(du_an)')
                        cur.execute('CREATE INDEX IF NOT EXISTS idx_pkl_lenh_xuat ON "pkl_danh_muc"(lenh_xuat)')
                        cur.execute('CREATE INDEX IF NOT EXISTS idx_pkl_ma_ct ON "pkl_danh_muc"(ma_cong_trinh)')
                        cur.execute('CREATE INDEX IF NOT EXISTS idx_pkl_trang_thai ON "pkl_danh_muc"(trang_thai_xuat)')
                        cur.execute('CREATE INDEX IF NOT EXISTS idx_pkl_search ON "pkl_danh_muc"(_search_norm)')

                    cur.execute(
                        """
                        INSERT OR REPLACE INTO _catalog_tables
                        (table_name, sheet_name, source_file, row_count, columns_json, synced_at)
                        VALUES (?, ?, ?, ?, ?, ?)
                        """,
                        (
                            tname,
                            str(tbl.get("sheet_name") or tname),
                            str(tbl.get("source_file") or "LAN_CloudCache"),
                            int(tbl.get("row_count") if tbl.get("row_count") is not None else len(rows)),
                            str(tbl.get("columns_json") or "[]"),
                            str(tbl.get("synced_at") or dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
                        ),
                    )
                    restored_tables.append(tname)

                # Dọn các bảng lan_*/hr_*/kh_* cũ không còn trong snapshot mới
                existing_lan = [
                    r[0]
                    for r in cur.execute(
                        "SELECT name FROM sqlite_master WHERE type='table' AND (name LIKE 'lan_%' OR name LIKE 'hr_%' OR name LIKE 'kh_%' OR name LIKE 'pr_%' OR name LIKE 'pkl_%')"
                    ).fetchall()
                ]
                for old_t in existing_lan:
                    if old_t not in incoming_names:
                        # Không bao giờ xóa bảng pkl_danh_muc hiện có nếu snapshot đến thiếu bảng này (VD máy LAN không có rclone đẩy lên)
                        if old_t == "pkl_danh_muc":
                            continue
                        cur.execute(f"DROP TABLE IF EXISTS {_quote_ident(old_t)}")
                        cur.execute("DELETE FROM _catalog_tables WHERE table_name = ?", (old_t,))

                conn.commit()
                data_engine._catalog_cache = None
                views = data_engine.ensure_semantic_views(conn)
            finally:
                conn.close()

    sop_res: dict[str, Any] = {"added_count": 0, "documents_count": len(sop_engine.docs_meta)}
    if docs and hasattr(sop_engine, "load_cloud_docs"):
        sop_res = sop_engine.load_cloud_docs(docs)

    return {
        "ok": True,
        "tables_restored": len(restored_tables),
        "table_names": restored_tables,
        "views": views,
        "docs_restored": sop_res.get("added_count", 0),
        "total_docs": sop_res.get("documents_count", len(sop_engine.docs_meta)),
    }


def _fetch_cloud_snapshot_dict() -> dict[str, Any] | None:
    """Đọc snapshot hiện tại trên `AI_CloudCache` (dùng để bảo toàn `pkl_danh_muc` khi máy đẩy không có rclone)."""
    csv_url = (
        f"https://docs.google.com/spreadsheets/d/{CONTROL_SHEET_ID}"
        f"/gviz/tq?tqx=out:csv&sheet={CLOUD_CACHE_TAB}"
    )
    with httpx.Client(timeout=15.0, follow_redirects=True) as client:
        resp = client.get(csv_url)
        resp.raise_for_status()
        csv_text = resp.text
    parsed_rows: list[tuple[int, str]] = []
    for row in csv.reader(io.StringIO(csv_text)):
        if len(row) < 4:
            continue
        raw_idx = str(row[0]).strip()
        if not raw_idx or not raw_idx.lstrip("-").isdigit():
            continue
        chunk_b64 = str(row[3]).strip()
        if chunk_b64:
            parsed_rows.append((int(raw_idx), chunk_b64))
    if not parsed_rows:
        return None
    parsed_rows.sort(key=lambda x: x[0])
    return deserialize_snapshot([c for _, c in parsed_rows])


def push_lan_snapshot_to_cloud(data_engine: Any, sop_engine: Any, force: bool = False) -> dict[str, Any]:
    """Đẩy snapshot dữ liệu LAN (`lan_*` + SOP/ISO) lên Google Sheet tab `AI_CloudCache` qua Apps Script WebApp."""
    global _last_pushed_hash
    with _bridge_lock:
        try:
            snapshot = build_lan_snapshot(data_engine, sop_engine)
            if not snapshot["tables"]:
                return {
                    "ok": False,
                    "skipped": True,
                    "reason": "no_lan_tables",
                }
            # Bảo vệ bảng pkl_danh_muc trên AI_CloudCache: nếu máy đang chạy không có pkl_danh_muc (chưa có rclone.exe),
            # tự giữ lại bảng pkl_danh_muc hiện có trên CloudCache thay vì ghi đè làm mất dữ liệu PKL của Render Cloud!
            has_local_pkl = any(
                str(t.get("table_name") or "") == "pkl_danh_muc" and int(t.get("row_count") or len(t.get("rows") or [])) > 0
                for t in snapshot["tables"]
            )
            if not has_local_pkl:
                try:
                    existing_snap = _fetch_cloud_snapshot_dict()
                    if existing_snap and isinstance(existing_snap.get("tables"), list):
                        cloud_pkl = next(
                            (
                                t for t in existing_snap["tables"]
                                if str(t.get("table_name") or "") == "pkl_danh_muc"
                                and int(t.get("row_count") or len(t.get("rows") or [])) > 0
                            ),
                            None,
                        )
                        if cloud_pkl:
                            snapshot["tables"].append(cloud_pkl)
                except Exception:
                    pass
            sha, chunks, gz_size = serialize_snapshot(snapshot)
            if not force and sha == _last_pushed_hash:
                return {
                    "ok": True,
                    "skipped": True,
                    "sha256": sha,
                    "tables": len(snapshot["tables"]),
                    "docs": len(snapshot["docs"]),
                    "chunks": len(chunks),
                    "gz_bytes": gz_size,
                }

            now_iso = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            payload = {
                "action": "save_cloud_snapshot",
                "sha256": sha,
                "synced_at": now_iso,
                "chunks": chunks,
            }
            with httpx.Client(timeout=25.0, follow_redirects=True) as client:
                resp = client.post(WEBAPP_URL, json=payload)
                resp.raise_for_status()
                body_text = resp.text.strip()
                try:
                    resp_json = resp.json()
                except Exception:
                    resp_json = {"raw": body_text[:300]}

            ok = bool(resp_json.get("ok", False)) if isinstance(resp_json, dict) else False
            if ok:
                _last_pushed_hash = sha
            return {
                "ok": ok,
                "sha256": sha,
                "synced_at": now_iso,
                "tables": len(snapshot["tables"]),
                "docs": len(snapshot["docs"]),
                "chunks": len(chunks),
                "gz_bytes": gz_size,
                "response": resp_json,
            }
        except Exception as exc:
            return {"ok": False, "error": str(exc)}


def pull_lan_snapshot_from_cloud(data_engine: Any, sop_engine: Any, force: bool = False) -> dict[str, Any]:
    """Tải snapshot nén từ Google Sheet tab `AI_CloudCache` và khôi phục bảng LAN + tài liệu SOP/ISO cho bản Cloud/Mobile."""
    global _last_pulled_hash
    with _bridge_lock:
        try:
            csv_url = (
                f"https://docs.google.com/spreadsheets/d/{CONTROL_SHEET_ID}"
                f"/gviz/tq?tqx=out:csv&sheet={CLOUD_CACHE_TAB}"
            )
            with httpx.Client(timeout=15.0, follow_redirects=True) as client:
                resp = client.get(csv_url)
                resp.raise_for_status()
                csv_text = resp.text

            parsed_rows: list[tuple[int, str, str, str]] = []
            reader = csv.reader(io.StringIO(csv_text))
            for row in reader:
                if len(row) < 4:
                    continue
                raw_idx = str(row[0]).strip()
                if not raw_idx or not raw_idx.lstrip("-").isdigit():
                    continue
                idx = int(raw_idx)
                synced_at = str(row[1]).strip()
                sha256 = str(row[2]).strip()
                chunk_b64 = str(row[3]).strip()
                if chunk_b64:
                    parsed_rows.append((idx, synced_at, sha256, chunk_b64))

            if not parsed_rows:
                return {"ok": False, "skipped": True, "reason": "empty_cloud_cache"}

            parsed_rows.sort(key=lambda x: x[0])
            remote_sha = parsed_rows[0][2]
            remote_synced_at = parsed_rows[0][1]

            if not force and remote_sha and remote_sha == _last_pulled_hash:
                return {
                    "ok": True,
                    "skipped": True,
                    "sha256": remote_sha,
                    "synced_at": remote_synced_at,
                }

            chunks = [r[3] for r in parsed_rows]
            snapshot = deserialize_snapshot(chunks)
            res = restore_lan_snapshot(data_engine, sop_engine, snapshot)
            if res.get("ok"):
                _last_pulled_hash = remote_sha
            res["sha256"] = remote_sha
            res["synced_at"] = remote_synced_at
            res["chunks"] = len(chunks)
            return res
        except Exception as exc:
            return {"ok": False, "error": str(exc)}
