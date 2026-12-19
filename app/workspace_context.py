from __future__ import annotations

import concurrent.futures
import ctypes
import datetime as dt
import re
import sys
import threading
import time
from pathlib import Path
from typing import Any

if sys.platform == "win32":
    import ctypes.wintypes as wintypes
else:
    wintypes = None  # type: ignore[assignment]

from app.text_utils import strip_accents, tokenize_vn

# Các cửa sổ hệ thống hoặc cửa sổ của chính KhoAI cần bỏ qua khi theo dõi phiên làm việc
_IGNORED_TITLE_SUBSTRINGS = (
    "khoai",
    "tro ly ai quan tri kho",
    "ai chatbot bo phan kho",
    "127.0.0.1",
    "localhost",
    "program manager",
    "task switching",
    "windows shell experience",
)

_IGNORED_PROCESS_TITLES = {
    "explorer.exe": {"", "program manager", "start", "search", "taskbar", "notification center"},
    "searchhost.exe": None,
    "shellexperiencehost.exe": None,
    "startmenuexperiencehost.exe": None,
    "lockapp.exe": None,
}

_BROWSER_PROCESSES = {
    "chrome.exe",
    "msedge.exe",
    "firefox.exe",
    "brave.exe",
    "opera.exe",
    "vivaldi.exe",
    "coccoc.exe",
}

_PDF_PROCESSES = {
    "acrobat.exe",
    "acrord32.exe",
    "foxitpdfreader.exe",
    "foxitreader.exe",
    "sumatrapdf.exe",
    "pdfxcview.exe",
    "nitropro.exe",
}

_SAP_PROCESSES = {
    "saplogon.exe",
    "sapgui.exe",
    "saplgpad.exe",
}

_SAP_TITLE_HINTS = (
    "sap easy access",
    "sap logon",
    "migo",
    "zmm07",
    "mb51",
    "mb52",
    "mmbe",
    "me23n",
    "vl06o",
    "vl02n",
    "mb23",
    "mb25",
)

_MAX_EXCEL_ROWS = 35
_MAX_EXCEL_COLS = 15


def _get_foreground_window_info() -> tuple[str, str]:
    """Lấy (window_title, process_name) của cửa sổ đang active trên Windows bằng ctypes (nhẹ, không crash)."""
    if sys.platform != "win32" or wintypes is None:
        return "", ""
    try:
        user32 = ctypes.windll.user32
        kernel32 = ctypes.windll.kernel32
        hwnd = user32.GetForegroundWindow()
        if not hwnd:
            return "", ""

        length = user32.GetWindowTextLengthW(hwnd)
        if length <= 0:
            return "", ""
        buf = ctypes.create_unicode_buffer(length + 1)
        user32.GetWindowTextW(hwnd, buf, length + 1)
        title = buf.value.strip()

        pid = wintypes.DWORD(0)
        user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
        proc_name = ""
        if pid.value:
            PROCESS_QUERY_LIMITED_INFORMATION = 0x1000
            h_proc = kernel32.OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, False, pid.value)
            if h_proc:
                try:
                    pbuf = ctypes.create_unicode_buffer(1024)
                    size = wintypes.DWORD(1024)
                    if kernel32.QueryFullProcessImageNameW(h_proc, 0, pbuf, ctypes.byref(size)):
                        proc_name = Path(pbuf.value).name
                finally:
                    kernel32.CloseHandle(h_proc)
        return title, proc_name
    except Exception:
        return "", ""


def _is_ignored_window(window_title: str, process_name: str) -> bool:
    title_clean = window_title.strip()
    if not title_clean:
        return True
    norm_title = strip_accents(title_clean)
    if any(sub in norm_title for sub in _IGNORED_TITLE_SUBSTRINGS):
        return True
    proc_low = process_name.strip().lower()
    if proc_low in _IGNORED_PROCESS_TITLES:
        ignored_set = _IGNORED_PROCESS_TITLES[proc_low]
        if ignored_set is None or title_clean.lower() in ignored_set:
            return True
    return False


def classify_window(window_title: str, process_name: str) -> str:
    """Phân loại ứng dụng người dùng đang làm việc: excel, google_sheets, sap_gui, word, pdf, browser, other."""
    t_low = window_title.strip().lower()
    t_norm = strip_accents(window_title)
    p_low = process_name.strip().lower()

    if p_low == "excel.exe" or t_low.endswith("- excel") or "microsoft excel" in t_low:
        return "excel"
    if "google sheets" in t_low or "google trang tinh" in t_norm:
        return "google_sheets"
    if p_low in _SAP_PROCESSES or any(h in t_low for h in _SAP_TITLE_HINTS):
        return "sap_gui"
    if p_low == "winword.exe" or t_low.endswith("- word") or "microsoft word" in t_low:
        return "word"
    if ".pdf" in t_low or p_low in _PDF_PROCESSES:
        return "pdf"
    if p_low in _BROWSER_PROCESSES:
        return "browser"
    return "other"


def _clean_google_sheet_title(window_title: str) -> str:
    s = window_title.strip()
    patterns = (
        r"\s*[-–—]\s*(?:Google\s+Trang\s+tính|Google\s+Sheets).*$",
        r"\s*[-–—]\s*(?:Google\s+Chrome|Microsoft\s+Edge|Mozilla\s+Firefox|Brave|Cốc\s+Cốc).*$",
    )
    for pat in patterns:
        s = re.sub(pat, "", s, flags=re.IGNORECASE).strip()
    return s


def _clean_doc_title(window_title: str) -> str:
    s = window_title.strip()
    patterns = (
        r"\s*[-–—]\s*(?:Adobe\s+Acrobat.*|Foxit.*|SumatraPDF.*|Microsoft\s+Word|Word|Excel|Google\s+Chrome|Microsoft\s+Edge|Mozilla\s+Firefox).*$",
    )
    for pat in patterns:
        s = re.sub(pat, "", s, flags=re.IGNORECASE).strip()
    return s


def _format_cell_value(val: Any) -> str:
    if val is None:
        return ""
    if isinstance(val, (dt.datetime, dt.date)):
        return val.strftime("%Y-%m-%d")
    if isinstance(val, float) and val.is_integer():
        return str(int(val))
    s = re.sub(r"\s+", " ", str(val)).strip()
    if len(s) > 60:
        s = s[:57] + "..."
    return s


def _build_markdown_table(rows: list[list[str]]) -> str:
    if not rows:
        return ""
    col_cnt = max(len(r) for r in rows)
    if col_cnt <= 0:
        return ""
    norm_rows = [r + [""] * (col_cnt - len(r)) for r in rows]

    def _esc(cell: str) -> str:
        return cell.replace("|", "\\|").replace("\n", " ")

    if len(norm_rows) == 1:
        header = [f"Cột {i + 1}" for i in range(col_cnt)]
        body = norm_rows
    else:
        header = [c or f"Cột {i + 1}" for i, c in enumerate(norm_rows[0])]
        body = norm_rows[1:]

    lines = [
        "| " + " | ".join(_esc(c) for c in header) + " |",
        "| " + " | ".join("---" for _ in header) + " |",
    ]
    for r in body:
        lines.append("| " + " | ".join(_esc(c) for c in r) + " |")
    return "\n".join(lines)


def _read_active_excel_selection() -> dict[str, Any]:
    """Kết nối COM chỉ đọc tới Microsoft Excel đang mở để lấy Workbook, Sheet, vùng đang bôi đen (tối đa 35x15)."""
    try:
        import pythoncom  # type: ignore
        import win32com.client  # type: ignore
    except Exception:
        return {}

    initialized = False
    try:
        pythoncom.CoInitialize()
        initialized = True
        excel = win32com.client.GetActiveObject("Excel.Application")
        if excel is None:
            return {}
        wb = excel.ActiveWorkbook
        ws = excel.ActiveSheet
        if wb is None or ws is None:
            return {}

        wb_name = str(getattr(wb, "Name", "") or "").strip()
        ws_name = str(getattr(ws, "Name", "") or "").strip()

        address = ""
        preview: list[list[str]] = []
        raw_rows = 0
        raw_cols = 0

        try:
            sel = excel.Selection
            if sel is not None:
                address = str(sel.Address(False, False) or "").strip()
                try:
                    raw_rows = int(sel.Rows.Count)
                    raw_cols = int(sel.Columns.Count)
                except Exception:
                    raw_rows, raw_cols = 0, 0

                # Giới hạn vùng đọc để không bao giờ treo khi người dùng bôi đen cả cột (1,048,576 dòng)
                capped_rows = min(max(raw_rows, 1), _MAX_EXCEL_ROWS)
                capped_cols = min(max(raw_cols, 1), _MAX_EXCEL_COLS)
                try:
                    sub_rng = sel.Resize(capped_rows, capped_cols)
                    val = sub_rng.Value
                except Exception:
                    val = sel.Value

                if val is not None:
                    if isinstance(val, tuple):
                        if val and isinstance(val[0], tuple):
                            grid = [
                                [_format_cell_value(c) for c in row[:_MAX_EXCEL_COLS]]
                                for row in val[:_MAX_EXCEL_ROWS]
                            ]
                        else:
                            grid = [[_format_cell_value(c) for c in val[:_MAX_EXCEL_COLS]]]
                    else:
                        grid = [[_format_cell_value(val)]]

                    # Loại bỏ các dòng hoàn toàn trống ở cuối
                    while grid and all(c == "" for c in grid[-1]):
                        grid.pop()
                    # Loại bỏ các cột hoàn toàn trống ở bên phải
                    while grid and grid[0] and all(r[-1] == "" for r in grid):
                        for r in grid:
                            r.pop()
                    preview = grid
        except Exception:
            # Excel đang ở chế độ gõ công thức trong ô -> vẫn giữ tên workbook & sheet
            pass

        return {
            "workbook": wb_name,
            "sheet": ws_name,
            "address": address,
            "total_selected_rows": raw_rows,
            "total_selected_cols": raw_cols,
            "selection_preview": preview,
            "selection_markdown": _build_markdown_table(preview) if preview else "",
        }
    except Exception:
        return {}
    finally:
        if initialized:
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass


class WorkspaceContextTracker:
    """Theo dõi nhẹ ngữ cảnh phiên làm việc (Excel, Google Sheets, SAP GUI, PDF, Word) để KhoAI tự hiểu màn hình người dùng."""

    def __init__(self, poll_interval: float = 1.5) -> None:
        self.poll_interval = max(0.5, float(poll_interval))
        self._lock = threading.RLock()
        self._stop_event = threading.Event()
        self._thread: threading.Thread | None = None
        self._last_state: dict[str, Any] = {
            "available": False,
            "app_type": "other",
            "process_name": "",
            "window_title": "",
            "captured_at": "",
        }
        self._match_cache: dict[tuple[str, str], tuple[str, list[str], list[dict[str, str]]]] = {}
        self._excel_cache: tuple[float, dict[str, Any]] | None = None
        self._excel_executor: concurrent.futures.ThreadPoolExecutor | None = None

    def get_last_app_type(self) -> str:
        with self._lock:
            return str(self._last_state.get("app_type") or "other")

    def _read_excel_selection_fast(self, timeout_sec: float = 0.35, ttl_sec: float = 3.0) -> dict[str, Any]:
        """Đọc vùng chọn Excel COM có cache 3s và hard timeout 0.35s để KHÔNG BAO GIỜ làm treo chat streaming."""
        now = time.monotonic()
        with self._lock:
            if self._excel_cache is not None and (now - self._excel_cache[0]) <= ttl_sec:
                return dict(self._excel_cache[1])
            if self._excel_executor is None:
                self._excel_executor = concurrent.futures.ThreadPoolExecutor(
                    max_workers=1, thread_name_prefix="KhoAI-ExcelCOM"
                )
            executor = self._excel_executor

        try:
            fut = executor.submit(_read_active_excel_selection)
            res = fut.result(timeout=timeout_sec)
            if isinstance(res, dict):
                with self._lock:
                    self._excel_cache = (time.monotonic(), res)
                return dict(res)
            return {}
        except Exception:
            # Timeout hoặc Excel bận -> trả về cache cũ nếu có, hoặc {} ngay lập tức
            with self._lock:
                if self._excel_cache is not None:
                    return dict(self._excel_cache[1])
            return {}

    def start(self) -> None:
        with self._lock:
            if self._thread is not None and self._thread.is_alive():
                return
            self._stop_event.clear()
            self._thread = threading.Thread(target=self._poll_loop, name="KhoAI-WorkspaceTracker", daemon=True)
            self._thread.start()

    def stop(self) -> None:
        self._stop_event.set()
        t = self._thread
        if t is not None and t.is_alive():
            t.join(timeout=2.0)

    def _poll_loop(self) -> None:
        while not self._stop_event.is_set():
            try:
                self.poll_once()
            except Exception:
                pass
            self._stop_event.wait(self.poll_interval)

    def poll_once(self) -> dict[str, Any]:
        """Đọc cửa sổ foreground hiện tại; bỏ qua cửa sổ KhoAI/hệ thống để giữ lại ứng dụng làm việc gần nhất."""
        title, proc = _get_foreground_window_info()
        if title and not _is_ignored_window(title, proc):
            app_type = classify_window(title, proc)
            now_str = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            with self._lock:
                self._last_state = {
                    "available": True,
                    "app_type": app_type,
                    "process_name": proc,
                    "window_title": title,
                    "captured_at": now_str,
                }
        with self._lock:
            return dict(self._last_state)

    def update_snapshot(self, window_title: str, process_name: str = "") -> dict[str, Any]:
        """Cập nhật trực tiếp trạng thái cửa sổ (hữu ích cho kiểm thử đơn vị)."""
        if _is_ignored_window(window_title, process_name):
            with self._lock:
                return dict(self._last_state)
        app_type = classify_window(window_title, process_name)
        now_str = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with self._lock:
            self._last_state = {
                "available": True,
                "app_type": app_type,
                "process_name": process_name,
                "window_title": window_title.strip(),
                "captured_at": now_str,
            }
            return dict(self._last_state)

    @staticmethod
    def _match_google_sheet(sheet_title: str, data_engine: Any) -> tuple[str, list[str]]:
        if not sheet_title or data_engine is None:
            return "", []
        title_norm = strip_accents(sheet_title).strip()
        title_toks = {t for t in tokenize_vn(title_norm) if len(t) >= 2}
        if not title_toks:
            return "", []

        best_label = ""
        best_score = 0.0
        try:
            for item in data_engine.get_google_sheets_config():
                lbl = str(item.get("label") or "").strip()
                if not lbl:
                    continue
                lbl_norm = strip_accents(lbl)
                lbl_toks = {t for t in tokenize_vn(lbl_norm) if len(t) >= 2}
                if not lbl_toks:
                    continue
                if lbl_norm in title_norm or title_norm in lbl_norm:
                    score = 1.0
                else:
                    inter = len(title_toks & lbl_toks)
                    score = inter / max(1, min(len(title_toks), len(lbl_toks)))
                if score > best_score and score >= 0.45:
                    best_score = score
                    best_label = lbl
        except Exception:
            pass

        matched_tables: list[str] = []
        try:
            catalog = data_engine.get_catalog()
            target_src = f"google sheets: {strip_accents(best_label)}" if best_label else ""
            for t in catalog:
                src_norm = strip_accents(str(t.get("source_file") or ""))
                sh_norm = strip_accents(str(t.get("sheet_name") or ""))
                if target_src and src_norm == target_src:
                    matched_tables.append(t["table_name"])
                elif not target_src:
                    sh_toks = {tk for tk in tokenize_vn(sh_norm + " " + src_norm) if len(tk) >= 2}
                    if sh_toks and (len(title_toks & sh_toks) / max(1, len(title_toks))) >= 0.5:
                        matched_tables.append(t["table_name"])
        except Exception:
            pass

        return best_label, matched_tables[:12]

    @staticmethod
    def _match_excel_tables(workbook_or_title: str, data_engine: Any) -> list[str]:
        if not workbook_or_title or data_engine is None:
            return []
        stem = Path(workbook_or_title).stem if "." in workbook_or_title else workbook_or_title
        stem_norm = strip_accents(stem).strip()
        toks = {t for t in tokenize_vn(stem_norm) if len(t) >= 2}
        if not toks:
            return []
        matched: list[str] = []
        try:
            for t in data_engine.get_catalog():
                src_norm = strip_accents(str(t.get("source_file") or ""))
                sh_norm = strip_accents(str(t.get("sheet_name") or ""))
                if stem_norm and (stem_norm in src_norm or stem_norm in sh_norm):
                    matched.append(t["table_name"])
                    continue
                cand_toks = {tk for tk in tokenize_vn(src_norm + " " + sh_norm) if len(tk) >= 2}
                if cand_toks and (len(toks & cand_toks) / max(1, len(toks))) >= 0.6:
                    matched.append(t["table_name"])
        except Exception:
            pass
        return matched[:12]

    @staticmethod
    def _match_sop_docs(window_title: str, sop_engine: Any) -> list[dict[str, str]]:
        if not window_title or sop_engine is None:
            return []
        cleaned = _clean_doc_title(window_title)
        cleaned_norm = strip_accents(re.sub(r"\.(pdf|docx?|pptx?)$", "", cleaned, flags=re.IGNORECASE)).strip()
        toks = {t for t in tokenize_vn(cleaned_norm) if len(t) >= 2}
        if not toks:
            return []
        matched: list[tuple[float, dict[str, str]]] = []
        try:
            docs = getattr(sop_engine, "docs_meta", None) or sop_engine.list_documents()
            for d in docs:
                fname = str(d.get("filename") or "")
                dtitle = str(d.get("title") or "")
                f_norm = strip_accents(Path(fname).stem)
                t_norm = strip_accents(dtitle)
                if cleaned_norm and (cleaned_norm in f_norm or f_norm in cleaned_norm or cleaned_norm in t_norm):
                    score = 1.0
                else:
                    cand_toks = {tk for tk in tokenize_vn(f_norm + " " + t_norm) if len(tk) >= 2}
                    score = len(toks & cand_toks) / max(1, min(len(toks), len(cand_toks))) if cand_toks else 0.0
                if score >= 0.45:
                    matched.append((score, {"filename": fname, "title": dtitle}))
        except Exception:
            pass
        matched.sort(key=lambda x: x[0], reverse=True)
        return [m[1] for m in matched[:5]]

    def get_context(
        self,
        data_engine: Any = None,
        sop_engine: Any = None,
        include_excel_selection: bool = False,
    ) -> dict[str, Any]:
        """Trả về ngữ cảnh phiên làm việc hiện tại (< 0.1ms từ cache nền; chỉ gọi Excel COM khi thực sự cần với timeout 0.35s)."""
        with self._lock:
            state = dict(self._last_state)
        if not state.get("available") and not state.get("captured_at"):
            state = self.poll_once()
        if not state.get("available"):
            return {
                "available": False,
                "app_type": "other",
                "process_name": "",
                "window_title": "",
                "display_label": "",
                "captured_at": "",
                "excel": {},
                "matched_sheet_label": "",
                "matched_tables": [],
                "matched_docs": [],
                "summary_text": "",
            }

        app_type = state["app_type"]
        win_title = state["window_title"]
        proc_name = state["process_name"]
        captured_at = state["captured_at"]

        excel_info: dict[str, Any] = {}
        matched_sheet_label = ""
        matched_tables: list[str] = []
        matched_docs: list[dict[str, str]] = []
        display_label = win_title

        cache_key = (app_type, win_title)
        cached_match = self._match_cache.get(cache_key)

        if app_type == "excel":
            if include_excel_selection:
                excel_info = self._read_excel_selection_fast(timeout_sec=0.35, ttl_sec=3.0)
            wb_name = excel_info.get("workbook") or _clean_doc_title(win_title)
            ws_name = excel_info.get("sheet") or ""
            addr = excel_info.get("address") or ""
            if ws_name and addr:
                display_label = f"Excel • {wb_name} ({ws_name} • {addr})"
            elif ws_name:
                display_label = f"Excel • {wb_name} ({ws_name})"
            else:
                display_label = f"Excel • {wb_name}"
            if cached_match is not None:
                matched_sheet_label, matched_tables, matched_docs = cached_match
            else:
                matched_tables = self._match_excel_tables(wb_name, data_engine)
                if len(self._match_cache) >= 32:
                    self._match_cache.clear()
                self._match_cache[cache_key] = ("", matched_tables, [])

        elif app_type == "google_sheets":
            sheet_title = _clean_google_sheet_title(win_title)
            if cached_match is not None:
                matched_sheet_label, matched_tables, matched_docs = cached_match
            else:
                matched_sheet_label, matched_tables = self._match_google_sheet(sheet_title, data_engine)
                if len(self._match_cache) >= 32:
                    self._match_cache.clear()
                self._match_cache[cache_key] = (matched_sheet_label, matched_tables, [])
            display_label = f"Google Sheets • {matched_sheet_label or sheet_title}"

        elif app_type == "sap_gui":
            display_label = f"SAP GUI • {win_title}"

        elif app_type == "word":
            doc_clean = _clean_doc_title(win_title)
            display_label = f"Word • {doc_clean}"
            if cached_match is not None:
                matched_sheet_label, matched_tables, matched_docs = cached_match
            else:
                matched_docs = self._match_sop_docs(win_title, sop_engine)
                if len(self._match_cache) >= 32:
                    self._match_cache.clear()
                self._match_cache[cache_key] = ("", [], matched_docs)

        elif app_type == "pdf":
            doc_clean = _clean_doc_title(win_title)
            display_label = f"PDF • {doc_clean}"
            if cached_match is not None:
                matched_sheet_label, matched_tables, matched_docs = cached_match
            else:
                matched_docs = self._match_sop_docs(win_title, sop_engine)
                if len(self._match_cache) >= 32:
                    self._match_cache.clear()
                self._match_cache[cache_key] = ("", [], matched_docs)

        elif app_type == "browser":
            display_label = f"Trình duyệt • {_clean_doc_title(win_title)}"

        summary_parts = [f"Đang mở: {display_label}"]
        if matched_tables:
            summary_parts.append(f"Bảng SQLite khớp: {', '.join(matched_tables[:5])}")
        if matched_docs:
            summary_parts.append(f"Tài liệu khớp: {', '.join(d['filename'] for d in matched_docs[:3])}")
        if excel_info.get("selection_preview"):
            summary_parts.append(
                f"Vùng chọn Excel: {excel_info.get('address', '')} ({len(excel_info['selection_preview'])} dòng)"
            )

        return {
            "available": True,
            "app_type": app_type,
            "process_name": proc_name,
            "window_title": win_title,
            "display_label": display_label,
            "captured_at": captured_at,
            "excel": excel_info,
            "matched_sheet_label": matched_sheet_label,
            "matched_tables": matched_tables,
            "matched_docs": matched_docs,
            "summary_text": " | ".join(summary_parts),
        }
