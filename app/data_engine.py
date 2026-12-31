from __future__ import annotations

import asyncio
import csv
import datetime as dt
import gc
import hashlib
import io
import json
import logging
import math
import os
import re
import sqlite3
import subprocess
import tempfile
import threading
import unicodedata
from pathlib import Path
from typing import Any

import httpx
from openpyxl import Workbook, load_workbook

from app.config import DATA_DIR, DB_PATH, EXCEL_DIR, GOOGLE_SHEETS_CONFIG_PATH, GSHEETS_DIR, ensure_directories
from app.text_utils import sanitize_identifier, strip_accents, tokenize_vn

logger = logging.getLogger(__name__)

DIEM_DANH_SHEET_ID = "1LI2jJZ1DpeTGZWDEbCIH5UJsvzqszllbWurS3cBDe-8"
DIEM_DANH_CHAMCONG_GID = "1084457137"
VTP_SHEET_ID = "1MZc2w_GY5RS0oMwVcBcfo9NN1l0m54j7q57GlGacKAw"
VTP_PR_GID = "383428969"
PKL_SHEET_ID = "1c3gaSNFEg1jSvESO7o3gZKCuHjqEGTYEol0zrkZkbjY"
XUAT_HANG_TP_SHEET_ID = "1_XVr0JZoqTz-Qj2Wa5nT34p5tJaAtEUToH9mgKJqVEk"

LAN_FOLDERS_CONFIG_PATH = DATA_DIR / "lan_folders.json"
DEFAULT_LAN_HR_FOLDER = r"\\172.18.100.60\working ddcvt\04-KHO\HỒ SƠ NHÂN SỰ PHÒNG KHO"

DEFAULT_LAN_FOLDERS: list[dict[str, Any]] = [
    {
        "path": r"\\172.18.100.60\working ddcvt\04-KHO\HỒ SƠ NHÂN SỰ PHÒNG KHO",
        "label": "Hồ sơ Nhân sự, Vân tay & Kế hoạch Tuần PHÒNG KHO (v2.2.0)",
        "enabled": True,
        "recent_only": False,
        "filter_mode": "hr_v2",
    },
    {
        "path": r"\\172.18.100.60\working ddcvt\04-KHO\02-Report",
        "label": "Báo cáo Phòng Kho (02-Report)",
        "enabled": True,
        "recent_only": True,
        "filter_mode": "all",
    },
    {
        "path": r"\\172.18.100.60\working ddcvt\04-KHO\KhoAI\DATA_BO_SUNG",
        "label": "Kho Data Bổ Sung (Thả file Sheet/Excel vào đây tự nạp)",
        "enabled": True,
        "recent_only": False,
        "filter_mode": "all",
    },
]

DEFAULT_GOOGLE_SHEETS: list[dict[str, Any]] = [
    {
        "sheet_id": "17qHm5WkscBofYR3y0k1lqn-NK-7GYO3y_gBMD-wrEwc",
        "slug": "thep",
        "label": "Báo cáo Nhập Xuất Thép (Kho Thép)",
        "url": "https://docs.google.com/spreadsheets/d/17qHm5WkscBofYR3y0k1lqn-NK-7GYO3y_gBMD-wrEwc/edit?gid=0#gid=0",
        "filename": "gs_thep.xlsx",
        "allowed_tabs": [
            "Thép",
            "zmm07",
            "z93",
            "Trang tính4",
            "tồn kho thực tế ",
            "TienDo_DB",
            "Incoming_DB",
            "TienDoNhap_DB",
        ],
        "enabled": True,
    },
    {
        "sheet_id": "1CaSqTkGwf5SEf2oWLuripnxBwOZvLc1q1kUq1n2EXYc",
        "slug": "camly",
        "label": "KHO CẨM LY (Kho Khí Dầu VLH)",
        "url": "https://docs.google.com/spreadsheets/d/1CaSqTkGwf5SEf2oWLuripnxBwOZvLc1q1kUq1n2EXYc/edit",
        "filename": "gs_camly.xlsx",
        "allowed_tabs": [
            "GiaoDich",
            "ZMM07",
            "Z93",
            "NHẬP LIỆU ",
            "KH GIAO HÀNG VLH",
            " KH GIAO HÀNG Sơn ",
            "hệ số quy đổi",
            "DS Dự Án",
            "TienDo_DB",
            "Incoming_DB",
            "TienDoNhap_DB",
        ],
        "enabled": True,
    },
    {
        "sheet_id": "1MZc2w_GY5RS0oMwVcBcfo9NN1l0m54j7q57GlGacKAw",
        "slug": "vtpluong",
        "label": "KHO VTP LƯƠNG (Kho VTP)",
        "url": "https://docs.google.com/spreadsheets/d/1MZc2w_GY5RS0oMwVcBcfo9NN1l0m54j7q57GlGacKAw/edit?gid=0#gid=0",
        "filename": "gs_vtpluong.xlsx",
        "allowed_tabs": ["MB51", "ZMM07", "Sheet5", "theo dõi PR"],
        "enabled": True,
    },
    {
        "sheet_id": "1le-Zm1FWnxe7iPCBMcWswr4t4gVvyfMT",
        "slug": "congnokhi",
        "label": "Theo dõi Công nợ Vỏ Khí (Live 2026)",
        "url": "https://docs.google.com/spreadsheets/d/1le-Zm1FWnxe7iPCBMcWswr4t4gVvyfMT/edit?gid=71481950#gid=71481950",
        "filename": "gs_congnokhi.xlsx",
        "gviz_tabs": [{"name": "BAOCAOCONGNO", "gid": "71481950"}],
        "enabled": True,
    },
    {
        "sheet_id": "1grXdXb05PGQbGyNq_UKF1Xe4gxenktbRQNioDIKQpuM",
        "slug": "tandung",
        "label": "Kho Thép Tận Dụng & Lịch sử Thép",
        "url": "https://docs.google.com/spreadsheets/d/1grXdXb05PGQbGyNq_UKF1Xe4gxenktbRQNioDIKQpuM/edit",
        "filename": "gs_tandung.xlsx",
        "allowed_tabs": ["THEP_TAN_DUNG", "LICH_SU_THEP"],
        "enabled": True,
    },
    {
        "sheet_id": "1o5QXVyuNtCuRC38TfOmWfreooB4YBUZ9I6_Vjul0yK4",
        "slug": "hinhanh",
        "label": "Kho Hình Ảnh & Chứng từ PDF",
        "url": "https://docs.google.com/spreadsheets/d/1o5QXVyuNtCuRC38TfOmWfreooB4YBUZ9I6_Vjul0yK4/edit",
        "filename": "gs_hinhanh.xlsx",
        "allowed_tabs": ["Hình Ảnh", "PDF"],
        "enabled": True,
    },
    {
        "sheet_id": DIEM_DANH_SHEET_ID,
        "slug": "diem_danh",
        "label": "Điểm danh hằng ngày",
        "url": f"https://docs.google.com/spreadsheets/d/{DIEM_DANH_SHEET_ID}/edit?gid={DIEM_DANH_CHAMCONG_GID}#gid={DIEM_DANH_CHAMCONG_GID}",
        "filename": "gs_diem_danh.xlsx",
        "csv_tabs": [{"name": "ChamCong", "gid": DIEM_DANH_CHAMCONG_GID}],
        "enabled": True,
    },
    {
        "sheet_id": XUAT_HANG_TP_SHEET_ID,
        "slug": "xuat_hang_tp",
        "label": "Báo cáo Xuất Hàng Thành Phẩm (NMVT)",
        "url": f"https://docs.google.com/spreadsheets/d/{XUAT_HANG_TP_SHEET_ID}/edit?gid=0#gid=0",
        "filename": "gs_xuat_hang_tp.xlsx",
        "allowed_tabs": ["Trang tính1"],
        "enabled": True,
    },
]


def _infer_sqlite_type(values: list[Any]) -> str:
    non_null = [v for v in values if v is not None and str(v).strip() != ""]
    if not non_null:
        return "TEXT"

    for v in non_null[:500]:
        if isinstance(v, bool):
            return "TEXT"
        s = str(v).strip()
        # Không ép mã có số 0 đứng đầu (VD: 0903112456) thành số.
        if isinstance(v, str) and re.fullmatch(r"[+-]?0\d+", s):
            return "TEXT"

    parsed = [_parse_numeric_value(v) for v in non_null[:500]]
    if any(v is None for v in parsed):
        return "TEXT"
    if all(isinstance(v, int) for v in parsed):
        return "INTEGER"
    return "REAL"


def _parse_numeric_value(value: Any) -> int | float | None:
    if isinstance(value, bool):
        return None
    if isinstance(value, int):
        return value
    if isinstance(value, float):
        return value if math.isfinite(value) else None

    normalized = str(value).strip().replace(" ", "").replace("\u00a0", "")
    if not normalized:
        return None
    if normalized in {"-", "--", "—", "–"}:
        return 0
    # Hỗ trợ số âm kế toán trong ngoặc đơn: (14) -> -14, (1.250) -> -1250
    is_neg_paren = False
    if normalized.startswith("(") and normalized.endswith(")") and len(normalized) > 2:
        is_neg_paren = True
        normalized = normalized[1:-1]

    if "," in normalized and "." in normalized:
        decimal_separator = "," if normalized.rfind(",") > normalized.rfind(".") else "."
        grouping_separator = "." if decimal_separator == "," else ","
        normalized = normalized.replace(grouping_separator, "")
        normalized = normalized.replace(decimal_separator, ".")
    elif "." in normalized and re.fullmatch(r"[+-]?\d{1,3}(?:\.\d{3})+", normalized):
        # Định dạng hàng nghìn kiểu Việt Nam / Excel kế toán: 4.570 -> 4570
        normalized = normalized.replace(".", "")
    elif "," in normalized:
        if re.fullmatch(r"[+-]?\d{1,3}(?:,\d{3})+(?:[eE][+-]?\d+)?", normalized):
            normalized = normalized.replace(",", "")
        else:
            normalized = normalized.replace(",", ".")

    try:
        number = float(normalized)
    except ValueError:
        return None
    if not math.isfinite(number):
        return None
    if is_neg_paren:
        number = -abs(number)
    return int(number) if number.is_integer() else number


def _convert_value(val: Any, col_type: str) -> Any:
    if val is None:
        return None
    if isinstance(val, (dt.datetime, dt.date, dt.time)):
        return val.isoformat()
    if isinstance(val, float) and val.is_integer():
        # Excel/Google Sheets lưu mã vật tư, số lô, số chứng từ dạng số thực (10000117.0) -> chuẩn hóa về số nguyên
        val = int(val)
    s = str(val).strip()
    if s == "":
        return None
    if col_type == "TEXT":
        # Chuẩn hóa chuỗi ngày dạng M/D/YYYY hoặc D/M/YYYY (VD: '10/13/2026', '1/27/2026' trong Kho Thép) sang ISO YYYY-MM-DD
        m_mdy = re.fullmatch(r"(\d{1,2})/(\d{1,2})/(20\d{2})", s)
        if m_mdy:
            a_d, b_d, y_d = int(m_mdy.group(1)), int(m_mdy.group(2)), int(m_mdy.group(3))
            mo_d, dy_d = (a_d, b_d) if a_d <= 12 else (b_d, a_d)
            try:
                return dt.date(y_d, mo_d, dy_d).isoformat()
            except ValueError:
                pass
    if col_type in {"INTEGER", "REAL"}:
        number = _parse_numeric_value(val)
        if number is not None:
            return number
    return s


def _is_pure_number_or_index_row(non_empty_strs: list[str]) -> bool:
    """Nhận diện dòng đánh số thứ tự cột (1, 2, 3, 4...) hoặc dòng thứ trong tuần (CN, T2, T3...) để bỏ qua."""
    if not non_empty_strs:
        return True
    num_cnt = sum(1 for c in non_empty_strs if re.fullmatch(r"-?\d+(\.\d+)?", c.replace(",", "")))
    if num_cnt == len(non_empty_strs):
        return True
    dow_set = {"cn", "t2", "t3", "t4", "t5", "t6", "t7", "sun", "mon", "tue", "wed", "thu", "fri", "sat"}
    dow_cnt = sum(1 for c in non_empty_strs if strip_accents(c) in dow_set)
    if len(non_empty_strs) >= 5 and (dow_cnt / len(non_empty_strs)) >= 0.6:
        return True
    return False


def _format_header_cell(val: Any) -> str:
    if val is None:
        return ""
    if isinstance(val, (dt.datetime, dt.date)):
        return f"Ngay_{val.strftime('%Y_%m_%d')}"
    s = str(val).replace("\r", " ").replace("\n", " ").strip()
    m_dt = re.match(r"^(\d{4}-\d{2}-\d{2})\s+00:00:00$", s)
    if m_dt:
        return f"Ngay_{m_dt.group(1).replace('-', '_')}"
    return re.sub(r"\s+", " ", s)


def _detect_header_row(rows: list[tuple[Any, ...]]) -> int:
    """Tự động nhận diện dòng tiêu đề bảng chính xác cho cả bảng chuẩn (dòng 1) lẫn bảng chấm công nhiều tầng (tới dòng 18)."""
    best_idx = 0
    best_score = -999
    scan_limit = min(len(rows), 18)
    header_keywords = {
        "stt", "ma nv", "ma so", "ho ten", "ho va ten", "phong ban", "xuong",
        "bo phan", "chuc danh", "chuc vu", "vi tri", "ngay sinh", "ma vt", "ma vat tu",
        "ten vt", "ten vat tu", "ton hien tai", "ma phieu", "loai phieu", "check in",
        "check out", "ma sap", "so luong", "du an", "batch", "material", "phan nhom",
    }

    for idx in range(scan_limit):
        row = rows[idx]
        non_empty = [_format_header_cell(c) for c in row if c is not None and str(c).strip() != ""]
        if len(non_empty) < 2 or _is_pure_number_or_index_row(non_empty):
            continue

        unique_count = len(set(non_empty))
        num_cells = sum(1 for c in non_empty if re.fullmatch(r"-?\d+(\.\d+)?", c.replace(",", "")))
        text_like = len(non_empty) - num_cells

        # Chuẩn hóa dấu gạch dưới '_' thành khoảng trắng để khớp cả 'Ma_VT' lẫn 'MÃ VT'
        norm_cells = [re.sub(r"[_/.-]+", " ", strip_accents(c)).strip() for c in non_empty]
        # Chỉ tính điểm từ khóa trên các ô có độ dài ngắn kiểu tiêu đề cột (<= 36 ký tự), tránh nhầm văn bản mô tả dài trong dòng dữ liệu
        short_headers_joined = " | ".join(nc for nc in norm_cells if len(nc) <= 36)
        kw_hits = sum(1 for kw in header_keywords if kw in short_headers_joined)

        all_text_bonus = 20 if (num_cells == 0 and unique_count == len(non_empty) and len(non_empty) >= 4) else 0
        top_row_bonus = 12 if idx == 0 and num_cells == 0 else 0

        score = unique_count * 3 + text_like * 2 - num_cells * 5 + kw_hits * 16 + all_text_bonus + top_row_bonus
        if unique_count >= 3 and text_like >= 2 and score > best_score:
            best_score = score
            best_idx = idx
    return best_idx


def _build_merged_headers_and_clean_rows(
    rows: list[tuple[Any, ...]], header_idx: int
) -> tuple[list[str], list[tuple[Any, ...]]]:
    """Hợp nhất tiêu đề nhiều tầng (VD: Ngày gộp ô + dòng phụ HC/TC bên dưới) và loại bỏ dòng đánh số cột trung gian."""
    raw_h = list(rows[header_idx])
    num_cols = len(raw_h)
    headers = [_format_header_cell(c) for c in raw_h]

    # Kiểm tra tối đa 4 dòng ngay dưới dòng tiêu đề xem có dòng phụ (HC/TC, NHẬP/XUẤT/CÔNG NỢ hoặc tên cột con) hay dòng đánh số 1,2,3 / T2,T3...
    data_start = header_idx + 1
    sub_hc_tc_row: tuple[Any, ...] | None = None
    sub_group_row: tuple[Any, ...] | None = None
    sub_desc_row: tuple[Any, ...] | None = None

    sub_header_vocab = {
        "nhap", "xuat", "cong no", "ton", "ton dau", "ton cuoi", "ton kho",
        "sl", "so luong", "gia tri", "thanh tien", "don gia", "dvt",
        "tu gio", "den gio", "tu gio...", "den gio...", "ngay thuong", "cn/le", "cn/le tet",
        "thuc te", "ke hoach", "chenh lech", "khi het", "khi nhap", "hc", "tc",
    }

    for look_idx in range(header_idx + 1, min(len(rows), header_idx + 5)):
        r = rows[look_idx]
        non_empty = [_format_header_cell(c) for c in r if c is not None and str(c).strip() != ""]
        if not non_empty:
            data_start = look_idx + 1
            continue

        norm_tokens = [strip_accents(c).strip() for c in non_empty]
        hc_tc_cnt = sum(1 for t in norm_tokens if t in {"hc", "tc"})
        if len(norm_tokens) >= 6 and (hc_tc_cnt / len(norm_tokens)) >= 0.5:
            sub_hc_tc_row = r
            data_start = look_idx + 1
            continue

        # Nhận diện dòng tiêu đề tầng 2 của bảng gộp ô (VD: C02 / GAS LỚN / Argon bên trên -> NHẬP / XUẤT / CÔNG NỢ bên dưới)
        if look_idx == header_idx + 1 and len(non_empty) >= 3:
            num_cnt_sub = sum(1 for c in non_empty if re.fullmatch(r"-?\d+(\.\d+)?", c.replace(",", "")))
            vocab_hits = sum(1 for t in norm_tokens if t in sub_header_vocab)
            has_merged_gaps = any(
                i + 1 < num_cols and headers[i] and not headers[i + 1]
                for i in range(num_cols)
            )
            first_empty = _format_header_cell(r[0]) == "" if len(r) > 0 else False
            repeated_sub = len(set(norm_tokens)) <= max(2, len(norm_tokens) // 2) and len(norm_tokens) >= 4
            if num_cnt_sub == 0 and (
                (vocab_hits / len(norm_tokens)) >= 0.5
                or (has_merged_gaps and first_empty and repeated_sub)
            ):
                sub_group_row = r
                data_start = look_idx + 1
                continue

        if _is_pure_number_or_index_row(non_empty):
            data_start = look_idx + 1
            continue

        # Bỏ qua dòng tiêu đề bị lặp lần 2 (VD: sheet 'Thép' lặp lại dòng header ở dòng 2 kèm thêm cột Material Document)
        if look_idx == header_idx + 1 and len(non_empty) >= 4:
            same_cnt = sum(
                1
                for i in range(min(num_cols, len(r)))
                if headers[i] and strip_accents(_format_header_cell(r[i])) == strip_accents(headers[i])
            )
            if same_cnt >= max(3, int(len(non_empty) * 0.6)):
                for i in range(len(r)):
                    extra_h = _format_header_cell(r[i])
                    if i < num_cols:
                        if not headers[i] and extra_h:
                            headers[i] = extra_h
                    elif extra_h:
                        headers.append(extra_h)
                        num_cols = len(headers)
                data_start = look_idx + 1
                continue

        # Nếu dòng ngay dưới header chứa mô tả bổ sung ở các cột mà header chính bị trống (VD: sheet NHAP CONG R2 + R3)
        first_3 = [strip_accents(_format_header_cell(r[i])) if i < len(r) else "" for i in range(min(4, len(r)))]
        if look_idx == header_idx + 1 and all(x == "" for x in first_3) and len(non_empty) >= 4:
            sub_desc_row = r
            data_start = look_idx + 1
            continue

        # Dòng tiêu đề nhóm phân cách (chỉ có 1-4 ô chữ như 'TĂNG CA KHỐI VĂN PHÒNG')
        if len(non_empty) <= 4 and len(headers) >= 10:
            first_cell_norm = strip_accents(_format_header_cell(r[0] if len(r) > 0 else ""))
            if any(k in first_cell_norm for k in ("tang ca", "bang cong", "khoi ", "ngay bat dau")):
                data_start = look_idx + 1
                continue

        # Đã chạm tới dòng dữ liệu nhân viên/vật tư thật
        break

    if sub_desc_row is not None:
        for i in range(num_cols):
            sub_v = _format_header_cell(sub_desc_row[i]) if i < len(sub_desc_row) else ""
            if not headers[i] and sub_v:
                headers[i] = sub_v
            elif headers[i] in {"TCHC", "TCTC"} and sub_v:
                headers[i] = f"{headers[i]}_{sub_v}"

    if sub_group_row is not None:
        # Lan truyền tiêu đề nhóm gộp ô (C02, GAS LỚN, Argon...) sang các cột trống liền kề rồi ghép với tầng 2 (NHẬP, XUẤT, CÔNG NỢ...)
        max_len = max(num_cols, len(sub_group_row))
        if len(headers) < max_len:
            headers.extend([""] * (max_len - len(headers)))
        last_group_h = ""
        for i in range(max_len):
            sub_v = _format_header_cell(sub_group_row[i]) if i < len(sub_group_row) else ""
            if headers[i]:
                last_group_h = headers[i]
                if sub_v:
                    headers[i] = f"{headers[i]}_{sub_v}"
            elif sub_v and last_group_h:
                headers[i] = f"{last_group_h}_{sub_v}"
            elif sub_v:
                headers[i] = sub_v

    if sub_hc_tc_row is not None:
        # Lan truyền ngày gộp ô (Merged Cell: cột chẵn có Ngay_2026_12_01, cột lẻ bên cạnh trống) rồi ghép _HC / _TC
        last_date_h = ""
        for i in range(num_cols):
            if headers[i].startswith("Ngay_"):
                last_date_h = headers[i]
            elif not headers[i] and last_date_h:
                headers[i] = last_date_h
            sub_v = _format_header_cell(sub_hc_tc_row[i]) if i < len(sub_hc_tc_row) else ""
            if sub_v.upper() in {"HC", "TC"} and headers[i]:
                headers[i] = f"{headers[i]}_{sub_v.upper()}"

    return headers, rows[data_start:]


def _extract_cross_platform_basename(raw_path: str) -> str:
    """Trích tên thư mục cuối cùng an toàn trên cả Windows lẫn Linux (PosixPath không coi '\\' là dấu phân cách)."""
    parts = [p for p in re.split(r"[\\/]+", str(raw_path or "").strip()) if p]
    return parts[-1] if parts else ""


def resolve_lan_folder_path(raw_path: str) -> str:
    """Tự động chuẩn hóa đường dẫn mạng LAN (kể cả khi người dùng gõ thiếu tên Share gốc như 172.18.100.60\\04-KHO\\...)."""
    s = raw_path.strip().strip('"').replace("/", "\\")
    if not s:
        return ""
    if re.match(r"^\d{1,3}(\.\d{1,3}){3}\\", s):
        s = "\\\\" + s

    p = Path(s)
    if p.exists():
        return str(p)

    # Nếu đường dẫn dạng \\IP\Subfolder không tồn tại trực tiếp -> dò trong danh sách ổ mạng đã map (net use)
    m_ip = re.match(r"^\\\\([^\\]+)\\(.+)$", s)
    if m_ip:
        host_ip, rest_rel = m_ip.group(1), m_ip.group(2)
        try:
            res = subprocess.run(
                ["net", "use"],
                capture_output=True,
                text=True,
                timeout=4,
                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
            )
            for line in res.stdout.splitlines():
                m_share = re.search(rf"(\\\\{re.escape(host_ip)}\\[^\s]+(?:\s+[^\s]+)*?)\s+Microsoft Windows Network", line)
                if m_share:
                    share_root = m_share.group(1).strip()
                    candidate = Path(share_root) / rest_rel
                    if candidate.exists():
                        return str(candidate)
        except Exception:
            pass
    return s


def extract_google_sheet_id(url_or_id: str) -> str | None:
    s = url_or_id.strip()
    if not s:
        return None
    m = re.search(r"/(?:spreadsheets|file)/d/([a-zA-Z0-9-_]+)", s)
    if m:
        return m.group(1)
    m2 = re.search(r"[?&]id=([a-zA-Z0-9-_]{20,})", s)
    if m2:
        return m2.group(1)
    if re.fullmatch(r"[a-zA-Z0-9-_]{20,}", s):
        return s
    return None


class WarehouseDataEngine:
    """Bộ nạp dữ liệu đa nguồn (Excel, CSV, Google Sheets) vào SQLite phục vụ truy vấn tức thì."""

    def __init__(self, db_path: Path = DB_PATH, excel_dir: Path = EXCEL_DIR) -> None:
        self.db_path = db_path
        self.excel_dir = excel_dir
        self._lock = threading.RLock()
        self.last_sync_at: str | None = None
        self.last_google_sync_status: dict[str, Any] = {}
        self._lan_manifest: dict[str, tuple[float, int]] = {}
        self._gsheets_manifest: dict[str, tuple[float, int]] = {}
        self._catalog_cache: list[dict[str, Any]] | None = None
        self._compact_schema_cache: tuple[int, int, str] | None = None

    def get_lan_folders_config(self) -> list[dict[str, Any]]:
        ensure_directories()
        if not LAN_FOLDERS_CONFIG_PATH.exists():
            LAN_FOLDERS_CONFIG_PATH.write_text(
                json.dumps(DEFAULT_LAN_FOLDERS, ensure_ascii=False, indent=2),
                encoding="utf-8",
            )
            return [dict(item) for item in DEFAULT_LAN_FOLDERS]
        try:
            data = json.loads(LAN_FOLDERS_CONFIG_PATH.read_text(encoding="utf-8"))
            return data if isinstance(data, list) else [dict(item) for item in DEFAULT_LAN_FOLDERS]
        except Exception:
            return [dict(item) for item in DEFAULT_LAN_FOLDERS]

    def save_lan_folders_config(self, folders: list[dict[str, Any]]) -> list[dict[str, Any]]:
        ensure_directories()
        LAN_FOLDERS_CONFIG_PATH.write_text(
            json.dumps(folders, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
        return folders

    def add_lan_folder(self, raw_path: str, label: str = "", recent_only: bool = True) -> dict[str, Any]:
        resolved = resolve_lan_folder_path(raw_path)
        p = Path(resolved)
        if not p.exists() or not p.is_dir():
            raise ValueError(f"Không truy cập được thư mục mạng '{raw_path}' (Đã dò: '{resolved}'). Hãy kiểm tra kết nối mạng LAN / ổ mạng Z:.")

        folders = self.get_lan_folders_config()
        for item in folders:
            if item["path"].lower() == resolved.lower():
                item["enabled"] = True
                item["recent_only"] = recent_only
                if label.strip():
                    item["label"] = label.strip()
                self.save_lan_folders_config(folders)
                return item

        new_item = {
            "path": resolved,
            "label": label.strip() or p.name,
            "enabled": True,
            "recent_only": recent_only,
        }
        folders.append(new_item)
        self.save_lan_folders_config(folders)
        return new_item

    def remove_lan_folder(self, folder_path: str) -> list[dict[str, Any]]:
        folders = [f for f in self.get_lan_folders_config() if f["path"].lower() != folder_path.strip().lower()]
        self.save_lan_folders_config(folders)
        self._lan_manifest.clear()
        return folders

    def _select_lan_files(self, folder: Path, recent_only: bool = True) -> list[Path]:
        """Chọn file Excel/CSV trong thư mục LAN; chế độ recent_only lấy 2 file mới nhất mỗi thư mục con để nạp cực nhanh (~2 giây)."""
        if not folder.exists():
            return []
        all_files = [
            f
            for f in list(folder.rglob("*.xlsx")) + list(folder.rglob("*.csv"))
            if f.is_file() and not f.name.startswith("~$")
        ]
        if not recent_only or len(all_files) <= 4:
            return sorted(all_files, key=lambda x: x.stat().st_mtime, reverse=True)

        by_parent: dict[Path, list[Path]] = {}
        for f in all_files:
            by_parent.setdefault(f.parent, []).append(f)

        selected: list[Path] = []
        for _parent, group in by_parent.items():
            # Ưu tiên trích xuất số tháng trong tên file (VD: THANG 12 > THANG 11 > THANG 10) kết hợp mtime
            def _month_sort_key(fp: Path) -> tuple[int, float]:
                m = re.search(r"thang\s*(\d{1,2})", strip_accents(fp.stem))
                m_num = int(m.group(1)) if m else 0
                return (m_num, fp.stat().st_mtime)

            group_sorted = sorted(group, key=_month_sort_key, reverse=True)
            selected.extend(group_sorted[:2])
        return selected

    def list_all_available_lan_files(self) -> list[dict[str, Any]]:
        """Liệt kê toàn bộ file Excel/CSV đang có trên các thư mục mạng LAN (kể cả các tháng cũ chưa nạp sẵn)."""
        out: list[dict[str, Any]] = []
        for f_cfg in self.get_lan_folders_config():
            if not f_cfg.get("enabled", True):
                continue
            root = Path(f_cfg["path"])
            if not root.exists():
                folder_basename = _extract_cross_platform_basename(f_cfg["path"])
                drive_fallback = DATA_DIR / "drive_cache" / folder_basename if folder_basename else None
                if drive_fallback and drive_fallback.exists():
                    root = drive_fallback
                else:
                    continue
            for fp in sorted(list(root.rglob("*.xlsx")) + list(root.rglob("*.csv")), key=lambda p: p.name.lower()):
                if fp.name.startswith("~$"):
                    continue
                st = fp.stat()
                out.append({
                    "filename": fp.name,
                    "relative_path": str(fp.relative_to(root)),
                    "full_path": str(fp),
                    "folder_label": f_cfg.get("label", root.name),
                    "size_kb": round(st.st_size / 1024, 1),
                    "modified_at": dt.datetime.fromtimestamp(st.st_mtime).strftime("%Y-%m-%d %H:%M:%S"),
                })
        return out

    def _connect(self, readonly: bool = False) -> sqlite3.Connection:
        ensure_directories()
        conn = sqlite3.connect(str(self.db_path), timeout=15.0, check_same_thread=False)
        conn.row_factory = sqlite3.Row
        conn.create_function("vn_norm", 1, lambda x: strip_accents(str(x or "")))
        conn.execute("PRAGMA busy_timeout = 5000;")
        if readonly:
            conn.execute("PRAGMA query_only = ON;")
        else:
            try:
                conn.execute("PRAGMA journal_mode = WAL;")
            except Exception:
                pass
        return conn

    def reload_all_files(self) -> dict[str, Any]:
        """Đọc toàn bộ file .xlsx và .csv trong thư mục data/excel vào SQLite cache."""
        with self._lock:
            ensure_directories()
            files = sorted(
                list(self.excel_dir.glob("*.xlsx")) + list(self.excel_dir.glob("*.csv")),
                key=lambda p: p.name.lower(),
            )
            # Bỏ qua file tạm của Excel (~$...)
            files = [f for f in files if not f.name.startswith("~$")]

            conn = self._connect(readonly=False)
            try:
                cur = conn.cursor()
                # Xóa các bảng Excel cục bộ cũ (giữ lại các bảng Google Sheets gs_*, mạng LAN lan_*, bảng SAP sap_* và bảng trạng thái _*)
                existing_tables = [
                    r[0]
                    for r in cur.execute(
                        "SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%' AND name NOT LIKE '\\_%' ESCAPE '\\' AND name NOT LIKE 'sap_%' AND name NOT LIKE 'lan_%' AND name NOT LIKE 'gs_%' AND name NOT LIKE 'hr_%' AND name NOT LIKE 'kh_%'"
                    ).fetchall()
                ]
                for t in existing_tables:
                    cur.execute(f'DROP TABLE IF EXISTS "{t}"')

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
                cur.execute("DELETE FROM _catalog_tables WHERE table_name NOT LIKE 'sap_%' AND table_name NOT LIKE 'lan_%' AND table_name NOT LIKE 'gs_%' AND table_name NOT LIKE 'hr_%' AND table_name NOT LIKE 'kh_%'")

                used_table_names: set[str] = {
                    r[0]
                    for r in cur.execute("SELECT name FROM sqlite_master WHERE type='table'").fetchall()
                }
                used_table_names.add("_catalog_tables")
                loaded_summary: list[dict[str, Any]] = []
                now_iso = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")

                for file_path in files:
                    if file_path.suffix.lower() == ".xlsx":
                        sheets_data = self._read_xlsx(file_path)
                    else:
                        sheets_data = self._read_csv(file_path)

                    for sheet_name, rows in sheets_data:
                        meta = self._ingest_sheet_into_cursor(
                            cur=cur,
                            rows=rows,
                            base_table_name=sanitize_identifier(sheet_name, fallback="sheet"),
                            sheet_display_name=sheet_name,
                            source_label=file_path.name,
                            used_table_names=used_table_names,
                            now_iso=now_iso,
                        )
                        if meta:
                            loaded_summary.append(meta)

                conn.commit()
                self._catalog_cache = None
                self.last_sync_at = now_iso
                return {
                    "synced_at": now_iso,
                    "files_count": len(files),
                    "tables_count": len(loaded_summary),
                    "tables": loaded_summary,
                }
            finally:
                conn.close()

    def _ingest_sheet_into_cursor(
        self,
        cur: sqlite3.Cursor,
        rows: list[tuple[Any, ...]],
        base_table_name: str,
        sheet_display_name: str,
        source_label: str,
        used_table_names: set[str],
        now_iso: str,
        row_predicate: Any | None = None,
    ) -> dict[str, Any] | None:
        if not rows:
            return None
        header_idx = _detect_header_row(rows)
        merged_headers, data_rows = _build_merged_headers_and_clean_rows(rows, header_idx)
        data_rows = [
            r
            for r in data_rows
            if any(c is not None and str(c).strip() != "" for c in r)
            and (row_predicate is None or row_predicate(r))
        ]
        if not merged_headers or not data_rows:
            return None

        tname = base_table_name
        suffix = 2
        while tname in used_table_names:
            tname = f"{base_table_name}_{suffix}"
            suffix += 1
        used_table_names.add(tname)

        col_defs: list[dict[str, str]] = []
        used_cols: set[str] = {"_row_id", "_search_norm"}
        active_indices: list[int] = []

        # Chỉ giới hạn tối đa 95 cột để bỏ qua các cột nháp trống ở xa bên phải bảng Excel
        for col_idx, raw_h in enumerate(merged_headers[:95]):
            h_str = str(raw_h or "").strip()
            if h_str and strip_accents(h_str).startswith("sync_json"):
                continue
            col_vals = [r[col_idx] if col_idx < len(r) else None for r in data_rows[:300]]
            if not h_str and not any(v is not None and str(v).strip() != "" for v in col_vals):
                continue
            if not h_str:
                h_str = f"Cot_{col_idx + 1}"
            c_clean = sanitize_identifier(h_str, fallback=f"col_{col_idx + 1}")
            c_sql = c_clean
            c_suffix = 2
            while c_sql in used_cols:
                c_sql = f"{c_clean}_{c_suffix}"
                c_suffix += 1
            used_cols.add(c_sql)

            c_type = _infer_sqlite_type(col_vals)
            col_defs.append(
                {
                    "name": c_sql,
                    "original_name": h_str,
                    "type": c_type,
                }
            )
            active_indices.append(col_idx)

        if not col_defs:
            return None

        cur.execute(f'DROP TABLE IF EXISTS "{tname}"')
        cols_ddl = ", ".join(f'"{c["name"]}" {c["type"]}' for c in col_defs)
        cur.execute(
            f'CREATE TABLE "{tname}" (_row_id INTEGER PRIMARY KEY AUTOINCREMENT, {cols_ddl}, "_search_norm" TEXT)'
        )

        placeholders = ", ".join(["?"] * (len(col_defs) + 1))
        insert_cols = ", ".join([f'"{c["name"]}"' for c in col_defs] + ['"_search_norm"'])
        insert_sql = f'INSERT INTO "{tname}" ({insert_cols}) VALUES ({placeholders})'

        batch: list[tuple[Any, ...]] = []
        for r in data_rows:
            converted_row: list[Any] = []
            norm_parts: list[str] = []
            for c_meta, orig_idx in zip(col_defs, active_indices):
                raw_val = r[orig_idx] if orig_idx < len(r) else None
                conv_val = _convert_value(raw_val, c_meta["type"])
                converted_row.append(conv_val)
                if conv_val is not None:
                    norm_parts.append(strip_accents(str(conv_val)[:400]))
            converted_row.append(" | ".join(norm_parts))
            batch.append(tuple(converted_row))

        if batch:
            cur.executemany(insert_sql, batch)
        cur.execute(f'CREATE INDEX IF NOT EXISTS "idx_{tname}_norm" ON "{tname}"("_search_norm")')

        cur.execute(
            """
            INSERT OR REPLACE INTO _catalog_tables (table_name, sheet_name, source_file, row_count, columns_json, synced_at)
            VALUES (?, ?, ?, ?, ?, ?)
            """,
            (
                tname,
                sheet_display_name,
                source_label,
                len(batch),
                json.dumps(col_defs, ensure_ascii=False),
                now_iso,
            ),
        )
        return {
            "table_name": tname,
            "sheet_name": sheet_display_name,
            "source_file": source_label,
            "row_count": len(batch),
            "columns": col_defs,
        }

    def _read_xlsx(
        self,
        file_path: Path,
        skip_sheets: set[str] | None = None,
        skip_hidden: bool = True,
        allowed_tabs_norm: set[str] | None = None,
    ) -> list[tuple[str, list[tuple[Any, ...]]]]:
        """Đọc file Excel vào RAM theo chế độ read_only, bỏ sớm các tab không cần thiết để tiết kiệm tối đa RAM (Render 512MB)."""
        raw_bytes = file_path.read_bytes()
        wb = load_workbook(filename=io.BytesIO(raw_bytes), data_only=True, read_only=True)
        result: list[tuple[str, list[tuple[Any, ...]]]] = []
        try:
            for sheet_name in wb.sheetnames:
                if skip_sheets and sheet_name.strip().upper() in skip_sheets:
                    continue
                if allowed_tabs_norm is not None:
                    sn_norm = strip_accents(sheet_name).strip()
                    if sn_norm not in allowed_tabs_norm and sn_norm.replace(" ", "") not in {
                        a.replace(" ", "") for a in allowed_tabs_norm
                    }:
                        continue
                ws = wb[sheet_name]
                if skip_hidden and getattr(ws, "sheet_state", "visible") != "visible":
                    continue
                rows = list(ws.iter_rows(values_only=True))
                result.append((sheet_name, rows))
        finally:
            wb.close()
            del raw_bytes
        return result

    def _short_lan_file_tag(self, fp: Path) -> str:
        norm = strip_accents(fp.stem)
        m_th = re.search(r"thang\s*(\d{1,2})", norm)
        th = f"t{m_th.group(1)}" if m_th else sanitize_identifier(fp.stem[:14], "f")
        prefix = "vp_" if ("tang ca" in norm or "nghi" in norm) else "bc_"
        return f"lan_{prefix}{th}"

    def sync_lan_folders(self, force: bool = False) -> dict[str, Any]:
        """Đồng bộ thông minh (Zero-Lock, đọc Excel ngoài _lock để không chặn dashboard/readers trên Cloud 0.1 vCPU)."""
        # 1. Chạy bộ nạp chuyên biệt v2.2.0 cho Nhân sự (Quản Lý Nhân Sự.xlsm, bỏ CCCD/BHXH), Vân tay (BẢNG CÔNG TRỰC TIẾP), Tăng ca (Google Sheet gid=514599121), Kế hoạch Tuần
        hr_v2_res: dict[str, Any] = {}
        try:
            from app.hr_v2_engine import sync_hr_v2_suite
            hr_v2_res = sync_hr_v2_suite(self, download_tang_ca=True)
        except Exception:
            pass

        folders_cfg = self.get_lan_folders_config()
        target_entries: list[tuple[Path, str]] = []
        for f_cfg in folders_cfg:
            if not f_cfg.get("enabled", True):
                continue
            raw_path = str(f_cfg["path"])
            f_mode = str(f_cfg.get("filter_mode") or ("hr_v2" if "nhan su" in strip_accents(raw_path) else "all"))
            # Tuyệt đối KHÔNG dump raw lan_* đối với thư mục HỒ SƠ NHÂN SỰ PHÒNG KHO (đã xử lý sạch qua hr_v2_engine để chống lộ CCCD/BHXH)
            if f_mode in ("hr_v2", "phong_kho_only") or "nhan su" in strip_accents(raw_path):
                continue
            p = Path(raw_path)
            if os.name != "nt" or not p.exists():
                # Chế độ Cloud / Linux / Mobile Server: tự động đọc từ bản gương Google Drive (data/drive_cache/<tên thư mục>)
                folder_basename = _extract_cross_platform_basename(raw_path)
                drive_fallback = DATA_DIR / "drive_cache" / folder_basename if folder_basename else None
                if drive_fallback and drive_fallback.exists():
                    p = drive_fallback
            if p.exists():
                for fp in self._select_lan_files(p, recent_only=bool(f_cfg.get("recent_only", True))):
                    target_entries.append((fp, f_mode))

        # Nếu đang tạm ngắt kết nối mạng LAN hoặc chưa có file nào -> giữ nguyên dữ liệu LAN đã lưu trong SQLite (không xóa!)
        if not target_entries:
            return {"changed": bool(hr_v2_res.get("ok")), "synced_files": 0, "offline_cached": True, "hr_v2": hr_v2_res}

        current_manifest: dict[str, tuple[float, int]] = {}
        for fp, _fmode in target_entries:
            try:
                st = fp.stat()
                current_manifest[str(fp)] = (round(st.st_mtime, 1), st.st_size)
            except OSError:
                continue

        if not force:
            if not self._lan_manifest and self.db_path.exists():
                conn_chk = self._connect(readonly=True)
                try:
                    has_st = conn_chk.execute(
                        "SELECT 1 FROM sqlite_master WHERE type='table' AND name='_lan_sync_state'"
                    ).fetchone()
                    if has_st:
                        self._lan_manifest = {
                            r["file_path"]: (float(r["mtime"]), int(r["fsize"]))
                            for r in conn_chk.execute("SELECT file_path, mtime, fsize FROM _lan_sync_state").fetchall()
                        }
                except Exception:
                    pass
                finally:
                    conn_chk.close()

            if self._lan_manifest and current_manifest == self._lan_manifest:
                return {"changed": False, "synced_files": len(current_manifest)}

        # Đọc trước toàn bộ file Excel/CSV LAN vào bộ nhớ NGOÀI self._lock để không bao giờ khóa API đọc (dashboard/chat)
        preloaded_files: list[tuple[Path, str, list[tuple[str, list[tuple[Any, ...]]]]]] = []
        for fp, f_mode in target_entries:
            try:
                if fp.suffix.lower() == ".xlsx":
                    s_list = self._read_xlsx(fp, skip_sheets={"SHEET1", "SHEET2", "NHAP CONG"})
                else:
                    s_list = self._read_csv(fp)
                preloaded_files.append((fp, f_mode, s_list))
            except Exception:
                continue

        if not preloaded_files:
            return {"changed": False, "synced_files": 0, "offline_cached": True}

        with self._lock:
            conn = self._connect(readonly=False)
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
                # Xóa các bảng LAN cũ để nạp mới
                old_lan = [
                    r[0]
                    for r in cur.execute(
                        "SELECT name FROM sqlite_master WHERE type='table' AND name LIKE 'lan_%'"
                    ).fetchall()
                ]
                for t in old_lan:
                    cur.execute(f'DROP TABLE IF EXISTS "{t}"')
                cur.execute("DELETE FROM _catalog_tables WHERE table_name LIKE 'lan_%'")

                used_tables = {
                    r[0] for r in cur.execute("SELECT name FROM sqlite_master WHERE type='table'").fetchall()
                }
                now_iso = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                loaded_tables: list[dict[str, Any]] = []
                has_loaded_master_hr = False
                pk_ids: set[str] = set()
                pk_names: set[str] = set()

                def _is_exact_phong_kho_row(row_tuple: tuple[Any, ...]) -> bool:
                    return any(
                        c is not None and strip_accents(str(c)).strip() == "phong kho"
                        for c in row_tuple
                    )

                def _is_phong_kho_member_row(row_tuple: tuple[Any, ...]) -> bool:
                    if _is_exact_phong_kho_row(row_tuple):
                        return True
                    if not pk_ids and not pk_names:
                        return False
                    for c in row_tuple[:7]:
                        if c is None:
                            continue
                        s_raw = str(c).strip()
                        if not s_raw:
                            continue
                        if s_raw.endswith(".0") and s_raw[:-2].isdigit():
                            s_raw = s_raw[:-2]
                        if s_raw in pk_ids:
                            return True
                        s_norm = re.sub(r"\s+", " ", strip_accents(s_raw)).strip()
                        if len(s_norm) >= 5 and s_norm in pk_names:
                            return True
                    return False

                # Bước 1: Trích lọc duy nhất các nhân viên có dữ liệu là 'PHÒNG KHO' từ DU LIEU NHAN SU mới nhất
                for fp, f_mode, s_list in preloaded_files:
                    if f_mode != "phong_kho_only":
                        continue
                    for sname, rows in s_list:
                        if sname.strip().upper() == "DU LIEU NHAN SU" and not has_loaded_master_hr:
                            meta_hr = self._ingest_sheet_into_cursor(
                                cur=cur,
                                rows=rows,
                                base_table_name="lan_nhan_su_phong_kho",
                                sheet_display_name=f"Hồ sơ Nhân sự PHÒNG KHO ({fp.stem})",
                                source_label=f"LAN: {fp.name}",
                                used_table_names=used_tables,
                                now_iso=now_iso,
                                row_predicate=_is_exact_phong_kho_row,
                            )
                            if meta_hr:
                                has_loaded_master_hr = True
                                loaded_tables.append(meta_hr)
                                pk_ids, pk_names = self._extract_pk_identity_sets(cur, meta_hr["table_name"])
                            break
                    if has_loaded_master_hr:
                        break

                # Bước 2: Nạp các bảng còn lại (nhân sự/chấm công lọc chặt PHÒNG KHO; báo cáo/DATA_BO_SUNG nạp sạch toàn bộ)
                for fp, f_mode, s_list in preloaded_files:
                    if f_mode == "phong_kho_only":
                        file_tag = self._short_lan_file_tag(fp)
                        for sname, rows in s_list:
                            if sname.strip().upper() == "DU LIEU NHAN SU":
                                continue
                            s_clean = sanitize_identifier(sname, fallback="sheet")
                            base_t = f"{file_tag}_{s_clean}"
                            meta = self._ingest_sheet_into_cursor(
                                cur=cur,
                                rows=rows,
                                base_table_name=base_t,
                                sheet_display_name=f"{sname} — PHÒNG KHO ({fp.stem})",
                                source_label=f"LAN: {fp.name}",
                                used_table_names=used_tables,
                                now_iso=now_iso,
                                row_predicate=_is_phong_kho_member_row,
                            )
                            if meta:
                                loaded_tables.append(meta)
                    else:
                        f_slug = sanitize_identifier(fp.stem, fallback="excel")[:18]
                        for sname, rows in s_list:
                            s_clean = sanitize_identifier(sname, fallback="sheet")
                            base_t = f"lan_data_{f_slug}_{s_clean}"
                            meta = self._ingest_sheet_into_cursor(
                                cur=cur,
                                rows=rows,
                                base_table_name=base_t,
                                sheet_display_name=f"{sname} — {fp.stem}",
                                source_label=f"LAN Share: {fp.name}",
                                used_table_names=used_tables,
                                now_iso=now_iso,
                            )
                            if meta:
                                loaded_tables.append(meta)

                cur.execute(
                    "CREATE TABLE IF NOT EXISTS _lan_sync_state (file_path TEXT PRIMARY KEY, mtime REAL, fsize INTEGER)"
                )
                cur.execute("DELETE FROM _lan_sync_state")
                for fpath_str, (mt, sz) in current_manifest.items():
                    cur.execute(
                        "INSERT INTO _lan_sync_state (file_path, mtime, fsize) VALUES (?, ?, ?)",
                        (fpath_str, mt, sz),
                    )

                self.ensure_semantic_views(conn)
                conn.commit()
                self._catalog_cache = None
                self._lan_manifest = current_manifest
                self.last_sync_at = now_iso
                return {
                    "changed": True,
                    "synced_at": now_iso,
                    "synced_files": len(current_manifest),
                    "tables_count": len(loaded_tables),
                }
            finally:
                conn.close()

    def _extract_pk_identity_sets(self, cur: sqlite3.Cursor, hr_table: str) -> tuple[set[str], set[str]]:
        """Lấy tập hợp Mã NV và Họ tên chuẩn của nhân sự thuộc đúng PHÒNG KHO."""
        pk_ids: set[str] = set()
        pk_names: set[str] = set()
        try:
            rows = cur.execute(f'SELECT * FROM "{hr_table}"').fetchall()
            for r in rows:
                d = dict(r)
                for k, v in d.items():
                    if v is None:
                        continue
                    if k in ("ma_nv", "msnv", "ma_so", "ma_so_nhan_vien"):
                        s_id = str(v).strip()
                        if s_id.endswith(".0") and s_id[:-2].isdigit():
                            s_id = s_id[:-2]
                        if s_id:
                            pk_ids.add(s_id)
                    elif "ho_ten" in k or "ho_va_ten" in k:
                        nm = re.sub(r"\s+", " ", strip_accents(str(v))).strip()
                        if len(nm) >= 5:
                            pk_names.add(nm)
        except Exception:
            pass
        return pk_ids, pk_names

    def load_lan_file_on_demand(self, filename_keyword: str) -> dict[str, Any]:
        """Nạp thêm một file Excel lịch sử bất kỳ (VD: 'thang 6', 'thang 8') từ thư mục mạng LAN — chỉ lọc nhân sự PHÒNG KHO."""
        avail = self.list_all_available_lan_files()
        kw_norm = strip_accents(filename_keyword)
        matched = [
            item
            for item in avail
            if kw_norm in strip_accents(item["filename"] + " " + item["relative_path"])
        ]
        if not matched:
            return {
                "matched": 0,
                "available_files": [a["relative_path"] for a in avail],
                "message": f"Không tìm thấy file nào khớp '{filename_keyword}' trên thư mục LAN.",
            }

        target_info = matched[0]
        fp = Path(target_info["full_path"])
        with self._lock:
            conn = self._connect(readonly=False)
            try:
                cur = conn.cursor()
                pk_ids, pk_names = set(), set()
                if self._has_table(conn, "hr_nhan_su"):
                    pk_ids, pk_names = self._extract_pk_identity_sets(cur, "hr_nhan_su")
                elif self._has_table(conn, "lan_nhan_su_phong_kho"):
                    pk_ids, pk_names = self._extract_pk_identity_sets(cur, "lan_nhan_su_phong_kho")

                def _od_pk_filter(row_tuple: tuple[Any, ...]) -> bool:
                    if any(c is not None and strip_accents(str(c)).strip() == "phong kho" for c in row_tuple):
                        return True
                    for c in row_tuple[:7]:
                        if c is None:
                            continue
                        s_raw = str(c).strip()
                        if s_raw.endswith(".0") and s_raw[:-2].isdigit():
                            s_raw = s_raw[:-2]
                        if s_raw and s_raw in pk_ids:
                            return True
                        s_norm = re.sub(r"\s+", " ", strip_accents(s_raw)).strip()
                        if len(s_norm) >= 5 and s_norm in pk_names:
                            return True
                    return False

                used_tables = {
                    r[0] for r in cur.execute("SELECT name FROM sqlite_master WHERE type='table'").fetchall()
                }
                now_iso = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                file_tag = self._short_lan_file_tag(fp) + "_od"
                sheets_data = self._read_xlsx(fp, skip_sheets={"SHEET1", "SHEET2", "NHAP CONG"})
                loaded: list[str] = []
                for sname, rows in sheets_data:
                    meta = self._ingest_sheet_into_cursor(
                        cur=cur,
                        rows=rows,
                        base_table_name=f"{file_tag}_{sanitize_identifier(sname, 'sh')}",
                        sheet_display_name=f"{sname} — PHÒNG KHO ({fp.stem})",
                        source_label=f"LAN: {fp.name}",
                        used_table_names=used_tables,
                        now_iso=now_iso,
                        row_predicate=_od_pk_filter,
                    )
                    if meta:
                        loaded.append(f"{meta['table_name']} ({meta['row_count']} dòng)")

                conn.commit()
                self._catalog_cache = None
                return {
                    "loaded_file": target_info["relative_path"],
                    "tables_created": loaded,
                }
            finally:
                conn.close()

    def _read_csv(self, file_path: Path) -> list[tuple[str, list[tuple[Any, ...]]]]:
        content = file_path.read_bytes()
        text = ""
        for enc in ("utf-8-sig", "utf-8", "cp1258", "latin-1"):
            try:
                text = content.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        reader = csv.reader(text.splitlines())
        rows = [tuple(r) for r in reader]
        return [(file_path.stem, rows)]

    # -------------------- QUẢN LÝ ĐA NGUỒN GOOGLE SHEETS --------------------

    def get_google_sheets_config(self) -> list[dict[str, Any]]:
        ensure_directories()
        if not GOOGLE_SHEETS_CONFIG_PATH.exists():
            GOOGLE_SHEETS_CONFIG_PATH.write_text(
                json.dumps(DEFAULT_GOOGLE_SHEETS, ensure_ascii=False, indent=2),
                encoding="utf-8",
            )
            return [dict(item) for item in DEFAULT_GOOGLE_SHEETS]
        try:
            items = json.loads(GOOGLE_SHEETS_CONFIG_PATH.read_text(encoding="utf-8"))
            if not isinstance(items, list):
                return [dict(x) for x in DEFAULT_GOOGLE_SHEETS]
            existing_ids = {str(it.get("sheet_id") or "") for it in items if isinstance(it, dict)}
            cfg_changed = False
            if DIEM_DANH_SHEET_ID not in existing_ids:
                default_dd = next((dict(x) for x in DEFAULT_GOOGLE_SHEETS if x["sheet_id"] == DIEM_DANH_SHEET_ID), None)
                if default_dd:
                    items.append(default_dd)
                    cfg_changed = True
            if PKL_SHEET_ID in existing_ids:
                items = [it for it in items if not (isinstance(it, dict) and str(it.get("sheet_id") or "") == PKL_SHEET_ID)]
                cfg_changed = True
            if XUAT_HANG_TP_SHEET_ID not in existing_ids:
                default_xh = next((dict(x) for x in DEFAULT_GOOGLE_SHEETS if x["sheet_id"] == XUAT_HANG_TP_SHEET_ID), None)
                if default_xh:
                    items.append(default_xh)
                    cfg_changed = True
            for it in items:
                if isinstance(it, dict) and str(it.get("sheet_id") or "") == VTP_SHEET_ID:
                    tabs = it.get("allowed_tabs")
                    if isinstance(tabs, list) and not any(strip_accents(str(t)).strip().lower() == "theo doi pr" for t in tabs):
                        tabs.append("theo dõi PR")
                        cfg_changed = True
            if cfg_changed:
                try:
                    GOOGLE_SHEETS_CONFIG_PATH.write_text(
                        json.dumps(items, ensure_ascii=False, indent=2),
                        encoding="utf-8",
                    )
                except Exception:
                    pass
            return items
        except Exception:
            return [dict(item) for item in DEFAULT_GOOGLE_SHEETS]

    def save_google_sheets_config(self, items: list[dict[str, Any]]) -> list[dict[str, Any]]:
        ensure_directories()
        GOOGLE_SHEETS_CONFIG_PATH.write_text(
            json.dumps(items, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
        return items

    def ingest_google_sheets_cache(self, force: bool = False) -> dict[str, Any]:
        """Nạp các file .xlsx đã đồng bộ trong data/gsheets vào SQLite dưới tiền tố gs_<slug>_<tab> (đọc Excel ngoài _lock)."""
        ensure_directories()
        cfg_list = [item for item in self.get_google_sheets_config() if item.get("enabled", True)]
        current_manifest: dict[str, tuple[float, int]] = {}
        valid_entries: list[tuple[dict[str, Any], Path]] = []

        for item in cfg_list:
            fp = GSHEETS_DIR / item["filename"]
            if fp.exists():
                try:
                    st = fp.stat()
                    current_manifest[str(fp)] = (round(st.st_mtime, 1), st.st_size)
                    valid_entries.append((item, fp))
                except OSError:
                    continue

        if not force and self.db_path.exists():
            if not self._gsheets_manifest:
                conn_chk = self._connect(readonly=True)
                try:
                    has_st = conn_chk.execute(
                        "SELECT 1 FROM sqlite_master WHERE type='table' AND name='_gsheets_sync_state'"
                    ).fetchone()
                    if has_st:
                        self._gsheets_manifest = {
                            r["file_path"]: (float(r["mtime"]), int(r["fsize"]))
                            for r in conn_chk.execute("SELECT file_path, mtime, fsize FROM _gsheets_sync_state").fetchall()
                        }
                except Exception:
                    pass
                finally:
                    conn_chk.close()

            if self._gsheets_manifest and current_manifest == self._gsheets_manifest:
                return {"changed": False, "sheets_files": len(valid_entries)}

        # Bước 1: Dọn sạch bảng gs_* cũ (ngắn gọn trong lock) rồi nạp TỪNG FILE MỘT để peak RAM luôn < 180MB (chống OOM trên Render 512MB)
        now_iso = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        loaded_tables: list[dict[str, Any]] = []

        with self._lock:
            conn = self._connect(readonly=False)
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
                old_gs = [
                    r[0]
                    for r in cur.execute(
                        "SELECT name FROM sqlite_master WHERE type='table' AND name LIKE 'gs_%'"
                    ).fetchall()
                ]
                for t in old_gs:
                    cur.execute(f'DROP TABLE IF EXISTS "{t}"')
                cur.execute("DELETE FROM _catalog_tables WHERE table_name LIKE 'gs_%'")
                used_tables = {
                    r[0] for r in cur.execute("SELECT name FROM sqlite_master WHERE type='table'").fetchall()
                }
                conn.commit()
            finally:
                conn.close()

        for item, fp in valid_entries:
            slug = sanitize_identifier(item.get("slug") or item["sheet_id"][:8], fallback="sheet")
            label = item.get("label") or fp.stem
            allowed_raw = item.get("allowed_tabs") or []
            allowed_norm = {strip_accents(t).strip() for t in allowed_raw if str(t).strip()}

            # Xác định sớm danh sách tab cần đọc để KHÔNG tốn RAM cho các tab rác/phụ
            read_filter: set[str] | None = set(allowed_norm) if allowed_norm else None
            if read_filter is not None:
                if slug == "diem_danh" or item.get("sheet_id") == DIEM_DANH_SHEET_ID:
                    read_filter.add("chamcong")
                if slug == "vtpluong" or item.get("sheet_id") == VTP_SHEET_ID:
                    read_filter.add("theo doi pr")
                if slug == "pkl" or item.get("sheet_id") == PKL_SHEET_ID:
                    read_filter.add("danh muc pkl")

            try:
                sheets_data = self._read_xlsx(fp, skip_hidden=True, allowed_tabs_norm=read_filter)
            except Exception:
                continue

            with self._lock:
                conn = self._connect(readonly=False)
                try:
                    cur = conn.cursor()
                    for sname, rows in sheets_data:
                        sname_norm = strip_accents(sname).strip()
                        if (
                            slug == "diem_danh" or item.get("sheet_id") == DIEM_DANH_SHEET_ID
                        ) and sname_norm.replace(" ", "") == "chamcong":
                            dd_meta = self._ingest_hr_diem_danh(cur=cur, rows=rows, now_iso=now_iso)
                            if dd_meta:
                                loaded_tables.append(dd_meta)
                            continue
                        if (
                            slug == "vtpluong" or item.get("sheet_id") == VTP_SHEET_ID
                        ) and sname_norm.replace(" ", "").lower() == "theodoipr":
                            pr_meta = self._ingest_pr_theo_doi(cur=cur, rows=rows, now_iso=now_iso)
                            if pr_meta:
                                loaded_tables.append(pr_meta)
                            continue
                        if (
                            slug == "pkl" or item.get("sheet_id") == PKL_SHEET_ID
                        ) and "danh muc pkl" in sname_norm:
                            pkl_meta = self._ingest_pkl_danh_muc(cur=cur, rows=rows, now_iso=now_iso)
                            if pkl_meta:
                                loaded_tables.append(pkl_meta)
                            continue
                        if slug == "xuat_hang_tp" or item.get("sheet_id") == XUAT_HANG_TP_SHEET_ID:
                            if not allowed_norm or sname_norm in allowed_norm:
                                xh_meta = self._ingest_xuat_hang_tp(cur=cur, rows=rows, now_iso=now_iso)
                                if xh_meta:
                                    loaded_tables.append(xh_meta)
                            continue
                        if allowed_norm and sname_norm not in allowed_norm:
                            continue
                        s_clean = sanitize_identifier(sname, fallback="tab")
                        base_t = f"gs_{slug}_{s_clean}"
                        meta = self._ingest_sheet_into_cursor(
                            cur=cur,
                            rows=rows,
                            base_table_name=base_t,
                            sheet_display_name=f"{sname.strip()} — {label}",
                            source_label=f"Google Sheets: {label}",
                            used_table_names=used_tables,
                            now_iso=now_iso,
                        )
                        if meta:
                            loaded_tables.append(meta)
                    conn.commit()
                finally:
                    conn.close()

            # Giải phóng RAM ngay sau mỗi file Google Sheet
            del sheets_data
            gc.collect()

        with self._lock:
            conn = self._connect(readonly=False)
            try:
                cur = conn.cursor()
                cur.execute(
                    "CREATE TABLE IF NOT EXISTS _gsheets_sync_state (file_path TEXT PRIMARY KEY, mtime REAL, fsize INTEGER)"
                )
                cur.execute("DELETE FROM _gsheets_sync_state")
                for fpath_str, (mt, sz) in current_manifest.items():
                    cur.execute(
                        "INSERT INTO _gsheets_sync_state (file_path, mtime, fsize) VALUES (?, ?, ?)",
                        (fpath_str, mt, sz),
                    )

                self.ensure_semantic_views(conn)
                conn.commit()
                self._catalog_cache = None
                self._gsheets_manifest = current_manifest
                self.last_sync_at = now_iso
                return {
                    "changed": True,
                    "synced_at": now_iso,
                    "sheets_files": len(valid_entries),
                    "tables_count": len(loaded_tables),
                }
            finally:
                conn.close()

    def ensure_semantic_views(self, conn: sqlite3.Connection | None = None) -> list[str]:
        """Tạo 5 SQLite VIEW chuẩn hóa trực tiếp từ từng file Google Sheets gốc (v_giao_dich, v_ton_kho, v_ke_hoach_giao_hang, v_cong_no_vo_khi, v_tang_ca)."""
        own_conn = conn is None
        if own_conn:
            conn = self._connect(readonly=False)
        created: list[str] = []
        try:
            tables = {
                r[0]
                for r in conn.execute("SELECT name FROM sqlite_master WHERE type='table'").fetchall()
            }

            def _cols(tname: str) -> set[str]:
                return {r[1] for r in conn.execute(f'PRAGMA table_info("{tname}")').fetchall()}

            def _cid(col: str) -> str:
                return (
                    f"CASE WHEN TRIM(CAST({col} AS TEXT)) LIKE '%.0' "
                    f"THEN substr(TRIM(CAST({col} AS TEXT)), 1, length(TRIM(CAST({col} AS TEXT))) - 2) "
                    f"ELSE TRIM(COALESCE(CAST({col} AS TEXT), '')) END"
                )

            def _safe_qty(col: str) -> str:
                return (
                    f"CASE WHEN CAST({col} AS TEXT) LIKE '%T00:00:00%' "
                    f"OR CAST({col} AS TEXT) LIKE '202_-__-__%' "
                    f"OR CAST({col} AS TEXT) LIKE '201_-__-__%' "
                    f"THEN 0.0 ELSE CAST(REPLACE(COALESCE(NULLIF(CAST({col} AS TEXT), ''), '0'), ',', '') AS REAL) END"
                )

            # 1. VIEW v_giao_dich (tổng hợp trực tiếp từ 3 file gốc: Kho Thép, Kho Cẩm Ly, Kho VTP Lương)
            gd_parts: list[str] = []
            if "gs_thep_thep" in tables:
                gd_parts.append(
                    f"""
                    SELECT 'Kho Thép' AS kho, 'Thép' AS sheet, 1 AS is_main,
                        substr(CAST(posting_date AS TEXT), 1, 10) AS ngay,
                        {_cid('material')} AS ma_vt, material_description AS ten_vt,
                        phan_nhom_material_group AS nhom_vt, {_cid('batch')} AS batch,
                        {_safe_qty('quantity')} AS so_luong,
                        CASE WHEN {_safe_qty('quantity')} > 0 THEN 'NHAP'
                             WHEN {_safe_qty('quantity')} < 0 THEN 'XUAT' ELSE 'KHAC' END AS loai_gd,
                        base_unit_of_measure AS dvt, project_name AS du_an, document_header_text AS dien_giai,
                        {_cid('material_document')} AS so_phieu, {_cid('purchase_order')} AS so_po,
                        '' AS movement_type, '' AS sloc, '' AS reason_for_movement, '' AS loai_cap_phat,
                        CASE
                            WHEN vn_norm(material_description) LIKE '%to hop thu hoi%' THEN 'Thép tổ hợp thu hồi'
                            WHEN vn_norm(material_description) LIKE '%to hop%' THEN 'Thép tổ hợp'
                            ELSE 'Thép nguyên liệu'
                        END AS mang_thep,
                        _search_norm
                    FROM gs_thep_thep
                    WHERE COALESCE(CAST(posting_date AS TEXT), '') != 'Posting Date'
                      AND COALESCE(CAST(quantity AS TEXT), '') != 'Quantity'
                    """
                )
            if "gs_thep_z93" in tables:
                gd_parts.append(
                    f"""
                    SELECT 'Kho Thép' AS kho, 'z93' AS sheet, 0 AS is_main,
                        substr(COALESCE(NULLIF(CAST(posting_date AS TEXT), ''), CAST(document_date AS TEXT)), 1, 10) AS ngay,
                        {_cid('material')} AS ma_vt, material_description AS ten_vt,
                        phan_nhom_material_group AS nhom_vt, CAST(batch AS TEXT) AS batch,
                        CAST(REPLACE(COALESCE(NULLIF(CAST(quantity AS TEXT), ''), CAST(qty_in_unit_of_entry AS TEXT), '0'), ',', '') AS REAL) AS so_luong,
                        CASE WHEN CAST(REPLACE(COALESCE(NULLIF(CAST(quantity AS TEXT), ''), CAST(qty_in_unit_of_entry AS TEXT), '0'), ',', '') AS REAL) > 0 THEN 'NHAP'
                             WHEN CAST(REPLACE(COALESCE(NULLIF(CAST(quantity AS TEXT), ''), CAST(qty_in_unit_of_entry AS TEXT), '0'), ',', '') AS REAL) < 0 THEN 'XUAT' ELSE 'KHAC' END AS loai_gd,
                        COALESCE(NULLIF(base_unit_of_measure, ''), unit_of_entry) AS dvt, wbs_description AS du_an, document_header_text AS dien_giai,
                        {_cid('material_document')} AS so_phieu, '' AS so_po,
                        CAST(movement_type AS TEXT) AS movement_type, {_cid('storage_location')} AS sloc,
                        '' AS reason_for_movement, '' AS loai_cap_phat,
                        CASE
                            WHEN vn_norm(material_description) LIKE '%to hop thu hoi%' THEN 'Thép tổ hợp thu hồi'
                            WHEN vn_norm(material_description) LIKE '%to hop%' THEN 'Thép tổ hợp'
                            ELSE 'Thép nguyên liệu'
                        END AS mang_thep,
                        _search_norm
                    FROM gs_thep_z93
                    WHERE COALESCE(CAST(posting_date AS TEXT), '') != 'Posting Date'
                      AND COALESCE(CAST(quantity AS TEXT), '') != 'Quantity'
                    """
                )
            if "gs_camly_giaodich" in tables:
                gd_parts.append(
                    f"""
                    SELECT 'Kho Khí Dầu VLH' AS kho, 'GiaoDich' AS sheet, 1 AS is_main,
                        substr(CAST(document_date AS TEXT), 1, 10) AS ngay,
                        {_cid('material')} AS ma_vt, material_description AS ten_vt,
                        phan_nhom_material_group AS nhom_vt, CAST(batch AS TEXT) AS batch,
                        CAST(REPLACE(COALESCE(NULLIF(CAST(qty_in_unit_of_entry AS TEXT), ''), '0'), ',', '') AS REAL) AS so_luong,
                        CASE WHEN CAST(REPLACE(COALESCE(NULLIF(CAST(qty_in_unit_of_entry AS TEXT), ''), '0'), ',', '') AS REAL) > 0 THEN 'NHAP'
                             WHEN CAST(REPLACE(COALESCE(NULLIF(CAST(qty_in_unit_of_entry AS TEXT), ''), '0'), ',', '') AS REAL) < 0 THEN 'XUAT' ELSE 'KHAC' END AS loai_gd,
                        unit_of_entry AS dvt, COALESCE(NULLIF(project_name, ''), don_vi_nhan) AS du_an, document_header_text AS dien_giai,
                        '' AS so_phieu, '' AS so_po, '' AS movement_type, '' AS sloc, '' AS reason_for_movement, '' AS loai_cap_phat, '' AS mang_thep, _search_norm
                    FROM gs_camly_giaodich
                    """
                )
            if "gs_camly_z93" in tables:
                gd_parts.append(
                    f"""
                    SELECT 'Kho Khí Dầu VLH' AS kho, 'Z93' AS sheet, 0 AS is_main,
                        substr(COALESCE(NULLIF(CAST(posting_date AS TEXT), ''), CAST(document_date AS TEXT)), 1, 10) AS ngay,
                        {_cid('material')} AS ma_vt, material_description AS ten_vt,
                        phan_nhom_material_group AS nhom_vt, {_cid('batch')} AS batch,
                        CAST(REPLACE(COALESCE(NULLIF(CAST(quantity AS TEXT), ''), CAST(qty_in_unit_of_entry AS TEXT), '0'), ',', '') AS REAL) AS so_luong,
                        CASE WHEN CAST(REPLACE(COALESCE(NULLIF(CAST(quantity AS TEXT), ''), CAST(qty_in_unit_of_entry AS TEXT), '0'), ',', '') AS REAL) > 0 THEN 'NHAP'
                             WHEN CAST(REPLACE(COALESCE(NULLIF(CAST(quantity AS TEXT), ''), CAST(qty_in_unit_of_entry AS TEXT), '0'), ',', '') AS REAL) < 0 THEN 'XUAT' ELSE 'KHAC' END AS loai_gd,
                        COALESCE(NULLIF(base_unit_of_measure, ''), unit_of_entry) AS dvt, COALESCE(NULLIF(project_name, ''), wbs_description) AS du_an, document_header_text AS dien_giai,
                        {_cid('material_document')} AS so_phieu, '' AS so_po,
                        CAST(movement_type_text AS TEXT) AS movement_type, {_cid('storage_location')} AS sloc,
                        '' AS reason_for_movement, '' AS loai_cap_phat, '' AS mang_thep, _search_norm
                    FROM gs_camly_z93
                    WHERE COALESCE(CAST(posting_date AS TEXT), '') != 'Posting Date'
                    """
                )
            if "gs_vtpluong_mb51" in tables:
                gd_parts.append(
                    f"""
                    SELECT 'Kho VTP' AS kho, 'MB51' AS sheet, 1 AS is_main,
                        substr(COALESCE(NULLIF(CAST(posting_date AS TEXT), ''), CAST(document_date AS TEXT)), 1, 10) AS ngay,
                        {_cid('material')} AS ma_vt, material_description AS ten_vt,
                        phan_nhom_material_group AS nhom_vt, CAST(batch AS TEXT) AS batch,
                        CAST(REPLACE(COALESCE(NULLIF(CAST(quantity AS TEXT), ''), CAST(qty_in_unit_of_entry AS TEXT), '0'), ',', '') AS REAL) AS so_luong,
                        CASE WHEN CAST(REPLACE(COALESCE(NULLIF(CAST(quantity AS TEXT), ''), CAST(qty_in_unit_of_entry AS TEXT), '0'), ',', '') AS REAL) > 0 THEN 'NHAP'
                             WHEN CAST(REPLACE(COALESCE(NULLIF(CAST(quantity AS TEXT), ''), CAST(qty_in_unit_of_entry AS TEXT), '0'), ',', '') AS REAL) < 0 THEN 'XUAT' ELSE 'KHAC' END AS loai_gd,
                        COALESCE(NULLIF(base_unit_of_measure, ''), unit_of_entry) AS dvt, COALESCE(NULLIF(project_name, ''), don_vi_nhan) AS du_an, document_header_text AS dien_giai,
                        {_cid('material_document')} AS so_phieu, {_cid('purchase_order')} AS so_po,
                        CAST(movement_type AS TEXT) AS movement_type, {_cid('storage_location')} AS sloc,
                        {_cid('reason_for_movement')} AS reason_for_movement,
                        CASE
                            WHEN TRIM(CAST(reason_for_movement AS TEXT)) IN ('1', '1.0') THEN 'Cấp mới'
                            WHEN TRIM(CAST(reason_for_movement AS TEXT)) IN ('2', '2.0') THEN 'Cấp đổi'
                            WHEN TRIM(CAST(reason_for_movement AS TEXT)) IN ('3', '3.0') THEN 'Cấp thâm niên'
                            ELSE ''
                        END AS loai_cap_phat,
                        '' AS mang_thep,
                        _search_norm
                    FROM gs_vtpluong_mb51
                    """
                )

            if gd_parts:
                conn.execute("DROP VIEW IF EXISTS v_giao_dich")
                conn.execute("CREATE VIEW v_giao_dich AS " + " UNION ALL ".join(gd_parts))
                created.append("v_giao_dich")
            elif "gs_tonghop_giaodich_nhapxuat" in tables:
                conn.execute("DROP VIEW IF EXISTS v_giao_dich")
                conn.execute(
                    """
                    CREATE VIEW v_giao_dich AS
                    SELECT
                        CASE
                            WHEN nguon_file LIKE '%thép%' OR nguon_file LIKE '%thep%' THEN 'Kho Thép'
                            WHEN nguon_file LIKE '%CẨM LY%' OR nguon_file LIKE '%Cẩm Ly%' THEN 'Kho Khí Dầu VLH'
                            WHEN nguon_file LIKE '%LƯƠNG%' OR nguon_file LIKE '%Lương%' THEN 'Kho VTP'
                            ELSE nguon_file
                        END AS kho,
                        nguon_sheet AS sheet,
                        CASE WHEN nguon_sheet IN ('Thép', 'GiaoDich', 'MB51') THEN 1 ELSE 0 END AS is_main,
                        COALESCE(NULLIF(CAST(posting_date AS TEXT), ''), CAST(document_date AS TEXT)) AS ngay,
                        CAST(material AS TEXT) AS ma_vt, material_description AS ten_vt,
                        phan_nhom_material_group AS nhom_vt, CAST(batch AS TEXT) AS batch,
                        CAST(REPLACE(COALESCE(NULLIF(CAST(quantity AS TEXT), ''), CAST(qty_in_unit_of_entry AS TEXT), '0'), ',', '') AS REAL) AS so_luong,
                        CASE
                            WHEN CAST(REPLACE(COALESCE(NULLIF(CAST(quantity AS TEXT), ''), CAST(qty_in_unit_of_entry AS TEXT), '0'), ',', '') AS REAL) > 0 THEN 'NHAP'
                            WHEN CAST(REPLACE(COALESCE(NULLIF(CAST(quantity AS TEXT), ''), CAST(qty_in_unit_of_entry AS TEXT), '0'), ',', '') AS REAL) < 0 THEN 'XUAT'
                            ELSE 'KHAC'
                        END AS loai_gd,
                        COALESCE(NULLIF(base_unit_of_measure, ''), unit_of_entry) AS dvt,
                        COALESCE(NULLIF(project_name, ''), don_vi_nhan) AS du_an,
                        document_header_text AS dien_giai,
                        CAST(material_document AS TEXT) AS so_phieu, CAST(purchase_order AS TEXT) AS so_po,
                        CAST(movement_type AS TEXT) AS movement_type, CAST(storage_location AS TEXT) AS sloc, _search_norm
                    FROM gs_tonghop_giaodich_nhapxuat
                    """
                )
                created.append("v_giao_dich")

            # 2. VIEW v_ton_kho (trực tiếp từ ZMM07 & Tồn thực tế của 3 kho)
            tk_parts: list[str] = []
            if "gs_thep_zmm07" in tables:
                tk_parts.append(
                    f"""
                    SELECT 'Kho Thép' AS kho, 'zmm07' AS sheet, 'Tồn hệ thống SAP (ZMM07)' AS loai_ton,
                        {_cid('ma_vat_tu_material')} AS ma_vt, dien_giai_material_description AS ten_vt,
                        phan_nhom_material_group AS nhom_vt, CAST(lo_batch AS TEXT) AS batch,
                        CAST(REPLACE(COALESCE(NULLIF(CAST(so_luong_ton_uu_unrestricted_used_sto AS TEXT), ''), '0'), ',', '') AS REAL) AS ton_kha_dung,
                        CAST(REPLACE(COALESCE(NULLIF(CAST(so_luong_ton_block_blocked_stock AS TEXT), ''), '0'), ',', '') AS REAL) AS ton_blocked,
                        ROUND(CAST(REPLACE(COALESCE(NULLIF(CAST(so_luong_ton_uu_unrestricted_used_sto AS TEXT), ''), '0'), ',', '') AS REAL) +
                              CAST(REPLACE(COALESCE(NULLIF(CAST(so_luong_ton_block_blocked_stock AS TEXT), ''), '0'), ',', '') AS REAL), 3) AS tong_ton,
                        0.0 AS ton_thuc_te, don_vi_tinh_chinh_base_unit AS dvt,
                        CAST(REPLACE(COALESCE(NULLIF(CAST(ton_quy_doi_theo_hsqd_qty_in_alt_unit AS TEXT), ''), '0'), ',', '') AS REAL) AS so_tam_quy_doi,
                        ton_quy_doi_theo_hsqd_qty_in_alt_unit AS ton_quy_doi, don_vi_tinh_quy_doi_alt_unit AS dvt_quy_doi,
                        ten_du_an_project_name AS du_an, '' AS vi_tri, {_cid('kho_sloc')} AS sloc, nha_may_plant AS plant,
                        CASE
                            WHEN vn_norm(dien_giai_material_description) LIKE '%to hop thu hoi%' THEN 'Thép tổ hợp thu hồi'
                            WHEN vn_norm(dien_giai_material_description) LIKE '%to hop%' THEN 'Thép tổ hợp'
                            ELSE 'Thép nguyên liệu'
                        END AS mang_thep,
                        _search_norm
                    FROM gs_thep_zmm07
                    """
                )
            if "gs_thep_ton_kho_thuc_te" in tables:
                tk_parts.append(
                    f"""
                    SELECT 'Kho Thép' AS kho, 'tồn kho thực tế' AS sheet, 'Tồn thực tế theo vị trí' AS loai_ton,
                        {_cid('ma_vat_tu')} AS ma_vt, ma_vat_tu_2 AS ten_vt,
                        '' AS nhom_vt, CAST(batch AS TEXT) AS batch,
                        0.0 AS ton_kha_dung, 0.0 AS ton_blocked,
                        CAST(REPLACE(COALESCE(NULLIF(CAST(so_luong AS TEXT), ''), '0'), ',', '') AS REAL) AS tong_ton,
                        CAST(REPLACE(COALESCE(NULLIF(CAST(so_luong AS TEXT), ''), '0'), ',', '') AS REAL) AS ton_thuc_te,
                        'Tấm' AS dvt, CAST(REPLACE(COALESCE(NULLIF(CAST(so_luong AS TEXT), ''), '0'), ',', '') AS REAL) AS so_tam_quy_doi,
                        so_luong AS ton_quy_doi, 'Tấm' AS dvt_quy_doi,
                        du_an AS du_an, vi_tri AS vi_tri, '' AS sloc, '' AS plant, 'Thép nguyên liệu' AS mang_thep, _search_norm
                    FROM gs_thep_ton_kho_thuc_te
                    """
                )
            if "gs_camly_zmm07" in tables:
                tk_parts.append(
                    f"""
                    SELECT 'Kho Khí Dầu VLH' AS kho, 'ZMM07' AS sheet, 'Tồn hệ thống SAP (ZMM07)' AS loai_ton,
                        {_cid('ma_vat_tu_material')} AS ma_vt, dien_giai_material_description AS ten_vt,
                        phan_nhom_material_group AS nhom_vt, CAST(lo_batch AS TEXT) AS batch,
                        CAST(REPLACE(COALESCE(NULLIF(CAST(so_luong_ton_uu_unrestricted_used_sto AS TEXT), ''), '0'), ',', '') AS REAL) AS ton_kha_dung,
                        0.0 AS ton_blocked,
                        CAST(REPLACE(COALESCE(NULLIF(CAST(so_luong_ton_uu_unrestricted_used_sto AS TEXT), ''), '0'), ',', '') AS REAL) AS tong_ton,
                        0.0 AS ton_thuc_te, don_vi_tinh_chinh_base_unit AS dvt,
                        CAST(REPLACE(COALESCE(NULLIF(CAST(ton_quy_doi_theo_hsqd_qty_in_alt_unit AS TEXT), ''), '0'), ',', '') AS REAL) AS so_tam_quy_doi,
                        ton_quy_doi_theo_hsqd_qty_in_alt_unit AS ton_quy_doi, don_vi_tinh_quy_doi_alt_unit AS dvt_quy_doi,
                        ten_du_an_project_name AS du_an, '' AS vi_tri, '' AS sloc, '' AS plant, '' AS mang_thep, _search_norm
                    FROM gs_camly_zmm07
                    """
                )
            if "gs_vtpluong_zmm07" in tables:
                tk_parts.append(
                    f"""
                    SELECT 'Kho VTP' AS kho, 'ZMM07' AS sheet, 'Tồn hệ thống SAP (ZMM07)' AS loai_ton,
                        {_cid('ma_vat_tu_material')} AS ma_vt, dien_giai_material_description AS ten_vt,
                        phan_nhom_material_group AS nhom_vt, CAST(lo_batch AS TEXT) AS batch,
                        CAST(REPLACE(COALESCE(NULLIF(CAST(so_luong_ton_uu_unrestricted_used_sto AS TEXT), ''), '0'), ',', '') AS REAL) AS ton_kha_dung,
                        CAST(REPLACE(COALESCE(NULLIF(CAST(so_luong_ton_block_blocked_stock AS TEXT), ''), '0'), ',', '') AS REAL) AS ton_blocked,
                        ROUND(CAST(REPLACE(COALESCE(NULLIF(CAST(so_luong_ton_uu_unrestricted_used_sto AS TEXT), ''), '0'), ',', '') AS REAL) +
                              CAST(REPLACE(COALESCE(NULLIF(CAST(so_luong_ton_block_blocked_stock AS TEXT), ''), '0'), ',', '') AS REAL), 3) AS tong_ton,
                        0.0 AS ton_thuc_te, don_vi_tinh_chinh_base_unit AS dvt,
                        CAST(REPLACE(COALESCE(NULLIF(CAST(ton_quy_doi_theo_hsqd_qty_in_alt_unit AS TEXT), ''), '0'), ',', '') AS REAL) AS so_tam_quy_doi,
                        ton_quy_doi_theo_hsqd_qty_in_alt_unit AS ton_quy_doi, don_vi_tinh_quy_doi_alt_unit AS dvt_quy_doi,
                        ten_du_an_project_name AS du_an, '' AS vi_tri, {_cid('kho_sloc')} AS sloc, nha_may_plant AS plant, '' AS mang_thep, _search_norm
                    FROM gs_vtpluong_zmm07
                    """
                )
            if "gs_vtpluong_sheet5" in tables:
                tk_parts.append(
                    f"""
                    SELECT 'Kho VTP' AS kho, 'Sheet5' AS sheet, 'Tồn thực tế theo vị trí' AS loai_ton,
                        {_cid('ma_vat_tu')} AS ma_vt, ten_vat_tu AS ten_vt,
                        nhom_vat_tu AS nhom_vt, CAST(lo AS TEXT) AS batch,
                        0.0 AS ton_kha_dung, 0.0 AS ton_blocked,
                        CAST(REPLACE(COALESCE(NULLIF(CAST(so_luong AS TEXT), ''), '0'), ',', '') AS REAL) AS tong_ton,
                        CAST(REPLACE(COALESCE(NULLIF(CAST(so_luong AS TEXT), ''), '0'), ',', '') AS REAL) AS ton_thuc_te,
                        dvt AS dvt, 0.0 AS so_tam_quy_doi, 0.0 AS ton_quy_doi, '' AS dvt_quy_doi,
                        '' AS du_an, TRIM(COALESCE(khu_vuc_ke, '') || ' ' || COALESCE(ke_so_o, '') || ' ' || COALESCE(tang, '')) AS vi_tri,
                        '' AS sloc, '' AS plant, '' AS mang_thep, _search_norm
                    FROM gs_vtpluong_sheet5
                    """
                )

            if tk_parts:
                conn.execute("DROP VIEW IF EXISTS v_ton_kho")
                conn.execute("CREATE VIEW v_ton_kho AS " + " UNION ALL ".join(tk_parts))
                created.append("v_ton_kho")

            # 3. VIEW v_ke_hoach_giao_hang
            kh_parts: list[str] = []
            if "gs_thep_trang_tinh4" in tables:
                kh_parts.append(
                    """
                    SELECT 'Kho Thép' AS kho, 'Trang tính4' AS sheet,
                        substr(CAST(ngay_du_kien_giao AS TEXT), 1, 10) AS ngay_du_kien,
                        CAST(so_ib AS TEXT) AS so_ib, don_vi_giao AS ncc,
                        CAST(ma_vat_tu AS TEXT) AS ma_vt, ten_vat_tu AS ten_vt,
                        CAST(REPLACE(COALESCE(NULLIF(CAST(so_luong AS TEXT), ''), '0'), ',', '') AS REAL) AS so_luong,
                        CAST(REPLACE(COALESCE(NULLIF(CAST(so_luong AS TEXT), ''), '0'), ',', '') AS REAL) AS sl_con_lai,
                        don_vi_tinh AS dvt, CAST(batch AS TEXT) AS batch, du_an AS du_an,
                        CAST(po AS TEXT) AS so_po, tinh_trang AS trang_thai, '' AS ngay_thuc_giao, '' AS ghi_chu, _search_norm
                    FROM gs_thep_trang_tinh4
                    """
                )
            if "gs_camly_kh_giao_hang_vlh" in tables:
                kh_parts.append(
                    """
                    SELECT 'Kho Khí Dầu VLH' AS kho, 'KH GIAO HÀNG VLH' AS sheet,
                        substr(CAST(delivery_date AS TEXT), 1, 10) AS ngay_du_kien,
                        CAST(delivery AS TEXT) AS so_ib, supplier AS ncc,
                        CAST(ma_vat_tu AS TEXT) AS ma_vt, ten_vat_tu AS ten_vt,
                        CAST(REPLACE(COALESCE(NULLIF(CAST(so_luong AS TEXT), ''), '0'), ',', '') AS REAL) AS so_luong,
                        CAST(REPLACE(COALESCE(NULLIF(CAST(remain_quantity AS TEXT), ''), '0'), ',', '') AS REAL) AS sl_con_lai,
                        don_vi AS dvt, CAST(batch AS TEXT) AS batch, project_name AS du_an,
                        CAST(purchasing_doc AS TEXT) AS so_po, trang_thai AS trang_thai, '' AS ngay_thuc_giao, ghi_chu, _search_norm
                    FROM gs_camly_kh_giao_hang_vlh
                    """
                )
            if "gs_camly_kh_giao_hang_son" in tables:
                kh_parts.append(
                    """
                    SELECT 'Kho Khí Dầu VLH' AS kho, 'KH GIAO HÀNG Sơn' AS sheet,
                        substr(CAST(delivery_date AS TEXT), 1, 10) AS ngay_du_kien,
                        CAST(delivery AS TEXT) AS so_ib, supplier AS ncc,
                        CAST(ma_vat_tu AS TEXT) AS ma_vt, ten_vat_tu AS ten_vt,
                        CAST(REPLACE(COALESCE(NULLIF(CAST(so_luong AS TEXT), ''), '0'), ',', '') AS REAL) AS so_luong,
                        CAST(REPLACE(COALESCE(NULLIF(CAST(remain_quantity AS TEXT), ''), '0'), ',', '') AS REAL) AS sl_con_lai,
                        don_vi AS dvt, CAST(batch AS TEXT) AS batch, project_name AS du_an,
                        CAST(purchasing_doc AS TEXT) AS so_po, trang_thai AS trang_thai, CAST(ngay_thuc_giao AS TEXT) AS ngay_thuc_giao, '' AS ghi_chu, _search_norm
                    FROM gs_camly_kh_giao_hang_son
                    """
                )
            if kh_parts:
                conn.execute("DROP VIEW IF EXISTS v_ke_hoach_giao_hang")
                conn.execute("CREATE VIEW v_ke_hoach_giao_hang AS " + " UNION ALL ".join(kh_parts))
                created.append("v_ke_hoach_giao_hang")

            # 4. VIEW v_cong_no_vo_khi (chuyển bảng ngang 11 loại khí -> bảng dọc chuẩn: thang_nam, loai_khi, nhap, xuat, cong_no)
            cn_tbl = next((t for t in tables if "baocaocongno" in t), "")
            if cn_tbl:
                cset = _cols(cn_tbl)
                month_col = "thang" if "thang" in cset else ("cot_1" if "cot_1" in cset else "")
                gas_groups = [
                    ("CO2", "c02_nhap", "c02_xuat", "c02_cong_no"),
                    ("GAS LỚN", "gas_lon_nhap", "gas_lon_xuat", "gas_lon_cong_no"),
                    ("Argon", "argon_nhap", "argon_xuat", "argon_cong_no"),
                    ("OXY LỒNG 16", "oxy_long_16_nhap", "oxy_long_16_xuat", "oxy_long_16_cong_no"),
                    ("KHÍ NITƠ CHAI 50L", "khi_nito_chai_5ol_nhap", "khi_nito_chai_5ol_xuat", "khi_nito_chai_5ol_cong_no"),
                    ("GAS LỚN - DK", "gas_lon_dk_nhap", "gas_lon_dk_xuat", "gas_lon_dk_cong_no"),
                    ("FERROLINE", "ferroline_nhap", "ferroline_xuat", "ferroline_cong_no"),
                    ("OXY CHAI 50L", "oxy_chai_50l_nhap", "oxy_chai_50l_xuat", "oxy_chai_50l_cong_no"),
                    ("OXY LỎNG", "oxy_long_nhap", "oxy_long_xuat", "oxy_long_cong_no"),
                    ("OXY LỒNG 16-40L", "oxy_long_16_40l_nhap", "oxy_long_16_40l_xuat", "oxy_long_16_40l_cong_no"),
                    ("CO2 PN", "c02_pn_nhap", "c02_pn_xuat", "c02_pn_cong_no"),
                ]
                cn_parts = []
                if month_col:
                    for idx_g, (g_label, c_n, c_x, c_cn) in enumerate(gas_groups):
                        if c_n in cset and c_x in cset and c_cn in cset:
                            use_n, use_x, use_cn = c_n, c_x, c_cn
                        elif month_col == "cot_1":
                            p_n, p_x, p_cn = f"cot_{2 + idx_g * 3}", f"cot_{3 + idx_g * 3}", f"cot_{4 + idx_g * 3}"
                            if p_n in cset and p_x in cset and p_cn in cset:
                                use_n, use_x, use_cn = p_n, p_x, p_cn
                            else:
                                continue
                        else:
                            continue
                        cn_parts.append(
                            f"""
                            SELECT "{month_col}" AS thang_nam, '{g_label}' AS loai_khi,
                                COALESCE(CAST("{use_n}" AS REAL), 0) AS nhap,
                                COALESCE(CAST("{use_x}" AS REAL), 0) AS xuat,
                                COALESCE(CAST("{use_cn}" AS REAL), 0) AS cong_no
                            FROM "{cn_tbl}"
                            WHERE "{month_col}" IS NOT NULL AND TRIM("{month_col}") != ''
                              AND (LOWER(TRIM("{month_col}")) LIKE 'tháng%' OR LOWER(TRIM("{month_col}")) LIKE 'thang%' OR LOWER(TRIM("{month_col}")) LIKE 'tổng%' OR LOWER(TRIM("{month_col}")) LIKE 'tong%')
                            """
                        )
                if cn_parts:
                    conn.execute("DROP VIEW IF EXISTS v_cong_no_vo_khi")
                    conn.execute("CREATE VIEW v_cong_no_vo_khi AS " + " UNION ALL ".join(cn_parts))
                    created.append("v_cong_no_vo_khi")

            # 5. VIEW v_cham_cong_van_tay (chuẩn hóa từ hr_cham_cong — tính sẵn chấm công + đối chiếu tăng ca 2 cột song song)
            conn.execute("DROP VIEW IF EXISTS v_cham_cong_van_tay")
            if "hr_cham_cong" in tables:
                conn.execute(
                    """
                    CREATE VIEW v_cham_cong_van_tay AS
                    SELECT ngay, ma_nv, ho_ten, bo_phan, vi_tri, cap_bac, trang_thai_cv, nhom_cham_cong,
                        check_in, vao_sang, ra_trua, vao_chieu, ra_chieu, check_out,
                        so_luot_goc, so_luot_hop_le, cac_luot_quet, trang_thai_cham_cong,
                        gio_tc_dk, gio_tc_thuc_te, chenh_lech_tc, khung_tc_dk,
                        so_phieu_tc, noi_dung_tc, trang_thai_tang_ca, nguon_file, _search_norm
                    FROM "hr_cham_cong"
                    """
                )
                created.append("v_cham_cong_van_tay")

            # 6. VIEW v_tang_ca (FULL UNION: các ngày có tăng ca từ vân tay + các ngày có ĐK tăng ca chưa có vân tay như 17/12, 18/12, 20/12)
            conn.execute("DROP VIEW IF EXISTS v_tang_ca")
            tc_union_parts: list[str] = []
            if "hr_cham_cong" in tables:
                tc_union_parts.append(
                    """
                    SELECT ngay, ma_nv, ho_ten, bo_phan, vi_tri, nhom_cham_cong,
                        so_phieu_tc AS so_phieu, khung_tc_dk, noi_dung_tc AS ly_do,
                        check_in, check_out, cac_luot_quet,
                        gio_tc_dk, gio_tc_thuc_te, chenh_lech_tc,
                        trang_thai_tang_ca, trang_thai_cham_cong,
                        'van_tay_doi_chieu' AS nguon_du_lieu, _search_norm
                    FROM "hr_cham_cong"
                    WHERE gio_tc_dk > 0 OR gio_tc_thuc_te > 0 OR trang_thai_tang_ca != 'Không tăng ca'
                    """
                )
            if "hr_tang_ca_dk" in tables:
                not_in_cc = (
                    'AND NOT EXISTS (SELECT 1 FROM "hr_cham_cong" cc WHERE cc.ma_nv = dk.ma_nv AND cc.ngay = dk.ngay)'
                    if "hr_cham_cong" in tables
                    else ""
                )
                join_hr = (
                    'LEFT JOIN "hr_nhan_su" ns ON dk.ma_nv = ns.ma_nv'
                    if "hr_nhan_su" in tables
                    else ""
                )
                sel_hr = (
                    "COALESCE(ns.ho_ten, MAX(dk.ho_ten)) AS ho_ten, COALESCE(ns.bo_phan, '') AS bo_phan, COALESCE(ns.vi_tri, '') AS vi_tri, COALESCE(ns.nhom_cham_cong, '') AS nhom_cham_cong"
                    if "hr_nhan_su" in tables
                    else "MAX(dk.ho_ten) AS ho_ten, '' AS bo_phan, '' AS vi_tri, '' AS nhom_cham_cong"
                )
                tc_union_parts.append(
                    f"""
                    SELECT dk.ngay AS ngay, dk.ma_nv AS ma_nv,
                        {sel_hr},
                        GROUP_CONCAT(DISTINCT dk.so_phieu) AS so_phieu,
                        GROUP_CONCAT(DISTINCT dk.tu_gio || '-' || dk.den_gio) AS khung_tc_dk,
                        GROUP_CONCAT(DISTINCT dk.noi_dung) AS ly_do,
                        '' AS check_in, '' AS check_out, '' AS cac_luot_quet,
                        ROUND(SUM(COALESCE(dk.so_gio_dk, 0)), 2) AS gio_tc_dk,
                        NULL AS gio_tc_thuc_te,
                        NULL AS chenh_lech_tc,
                        'Chưa có dữ liệu vân tay' AS trang_thai_tang_ca,
                        'Chưa cập nhật vân tay' AS trang_thai_cham_cong,
                        'dang_ky_google_sheet' AS nguon_du_lieu,
                        GROUP_CONCAT(dk._search_norm, ' ') AS _search_norm
                    FROM "hr_tang_ca_dk" dk
                    {join_hr}
                    WHERE dk.ngay != '' AND dk.ma_nv != '' {not_in_cc}
                    GROUP BY dk.ma_nv, dk.ngay
                    """
                )
            if tc_union_parts:
                conn.execute("CREATE VIEW v_tang_ca AS " + " UNION ALL ".join(tc_union_parts))
                created.append("v_tang_ca")

            # 7. VIEW v_ke_hoach_tuan (chuẩn hóa từ kh_ke_hoach_tuan — giữ nguyên tab_nhan_su đã .strip())
            conn.execute("DROP VIEW IF EXISTS v_ke_hoach_tuan")
            if "kh_ke_hoach_tuan" in tables:
                conn.execute(
                    """
                    CREATE VIEW v_ke_hoach_tuan AS
                    SELECT tab_nhan_su, ma_nv, vi_tri, trang_thai_cv, tuan_bao_cao,
                        ten_cong_viec, nguoi_phu_trach, nguoi_ho_tro, du_an,
                        ngay_bat_dau, ngay_ket_thuc, so_ngay, phu_thuoc,
                        trang_thai, tien_do_pct, trang_thai_ban_giao, con_lai_ngay,
                        ghi_chu, _search_norm
                    FROM "kh_ke_hoach_tuan"
                    """
                )
                created.append("v_ke_hoach_tuan")

            # 8. VIEW v_diem_danh (Báo cáo đi làm hằng ngày từ hr_diem_danh LEFT JOIN hr_nhan_su theo ma_nv)
            conn.execute("DROP VIEW IF EXISTS v_diem_danh")
            if "hr_diem_danh" in tables:
                dd_cols = {r[1] for r in conn.execute('PRAGMA table_info("hr_diem_danh")').fetchall()}
                sel_hotro = "dd.nguoi_ho_tro" if "nguoi_ho_tro" in dd_cols else "'' AS nguoi_ho_tro"
                sel_cv = "dd.cong_viec" if "cong_viec" in dd_cols else "'' AS cong_viec"
                if "hr_nhan_su" in tables:
                    conn.execute(
                        f"""
                        CREATE VIEW v_diem_danh AS
                        SELECT dd.ngay,
                            dd.ma_nv,
                            COALESCE(NULLIF(TRIM(dd.ho_ten), ''), ns.ho_ten, '') AS ho_ten,
                            COALESCE(ns.vi_tri, '') AS vi_tri,
                            COALESCE(ns.bo_phan, '') AS bo_phan,
                            COALESCE(ns.nhom_cham_cong, '') AS nhom_cham_cong,
                            dd.trang_thai,
                            {sel_hotro},
                            {sel_cv},
                            dd.ghi_chu,
                            TRIM(COALESCE(dd._search_norm, '') || ' ' || COALESCE(ns._search_norm, '')) AS _search_norm
                        FROM "hr_diem_danh" dd
                        LEFT JOIN "hr_nhan_su" ns ON dd.ma_nv = ns.ma_nv
                        """
                    )
                else:
                    conn.execute(
                        f"""
                        CREATE VIEW v_diem_danh AS
                        SELECT dd.ngay,
                            dd.ma_nv,
                            dd.ho_ten,
                            '' AS vi_tri,
                            '' AS bo_phan,
                            '' AS nhom_cham_cong,
                            dd.trang_thai,
                            {sel_hotro},
                            {sel_cv},
                            dd.ghi_chu,
                            dd._search_norm
                        FROM "hr_diem_danh" dd
                        """
                    )
                created.append("v_diem_danh")

            # 9. VIEW v_theo_doi_pr (Theo dõi PR Kho VTP từ pr_theo_doi)
            conn.execute("DROP VIEW IF EXISTS v_theo_doi_pr")
            if "pr_theo_doi" in tables:
                conn.execute(
                    """
                    CREATE VIEW v_theo_doi_pr AS
                    SELECT stt, ngay_pr, so_pr, du_an, ma_vt, ten_vt, dvt, batch,
                        so_luong_pr, noi_giao_hang, nguoi_de_nghi, nguoi_mua_hang, ghi_chu,
                        sl_ve_chua_po, sl_da_nhap_kho, sl_chua_ve, ngay_kiem_tra,
                        trang_thai, chi_tiet_trang_thai, _search_norm
                    FROM "pr_theo_doi"
                    """
                )
                created.append("v_theo_doi_pr")

            # 10. VIEW v_no_phieu_thep (Tính nợ phiếu xuất thép tấm/cây: gs_thep_thep LEFT JOIN gs_thep_tiendo_db)
            conn.execute("DROP VIEW IF EXISTS v_no_phieu_thep")
            if "gs_thep_thep" in tables and "gs_thep_tiendo_db" in tables:
                td_cols = _cols("gs_thep_tiendo_db")
                col_xuong = "vi_tri_xuong_o" if "vi_tri_xuong_o" in td_cols else ("vi_tri_xuong" if "vi_tri_xuong" in td_cols else "''")
                col_xuat = "vi_tri_xuat_p" if "vi_tri_xuat_p" in td_cols else ("vi_tri_xuat" if "vi_tri_xuat" in td_cols else "''")
                col_lcgn = "lan_cap_gan_nhat" if "lan_cap_gan_nhat" in td_cols else "''"
                lan_exprs = [
                    f"CASE WHEN TRIM(COALESCE(MAX(CAST({lc} AS TEXT)), '')) != '' THEN ' | L{i}: ' || TRIM(CAST(MAX(CAST({lc} AS TEXT)) AS TEXT)) ELSE '' END"
                    for i, lc in enumerate(("lan_1", "lan_2", "lan_3", "lan_4", "lan_5", "lan_6", "lan_7"), start=1)
                    if lc in td_cols
                ]
                lich_su_sql = (
                    f"LTRIM({' || '.join(lan_exprs)}, ' |')" if lan_exprs else "''"
                )
                alt_qty_norm = (
                    f"CASE "
                    f"WHEN TRIM(COALESCE(CAST(alt_unit AS TEXT), '')) IN ('TAM', 'tam', 'Tam', 'CAY', 'cay', 'Cay', 'Tấm', 'tấm', 'TẤM', 'Cây', 'cây', 'CÂY') "
                    f" AND ABS({_safe_qty('quantity_in_alt_unit')}) >= 500.0 "
                    f" AND (ABS({_safe_qty('quantity_in_alt_unit')}) - CAST(ABS({_safe_qty('quantity_in_alt_unit')}) / 1000 AS INTEGER) * 1000.0 < 0.001 "
                    f"      OR (ABS({_safe_qty('quantity')}) > 0 AND ABS({_safe_qty('quantity')}) / ABS({_safe_qty('quantity_in_alt_unit')}) < 30.0)) "
                    f"THEN {_safe_qty('quantity_in_alt_unit')} / 1000.0 "
                    f"ELSE {_safe_qty('quantity_in_alt_unit')} END"
                )
                dvt_norm = (
                    "CASE TRIM(COALESCE(CAST(alt_unit AS TEXT), '')) "
                    "WHEN 'Tấm' THEN 'TAM' WHEN 'tấm' THEN 'TAM' WHEN 'TẤM' THEN 'TAM' "
                    "WHEN 'Cây' THEN 'CAY' WHEN 'cây' THEN 'CAY' WHEN 'CÂY' THEN 'CAY' "
                    "ELSE UPPER(TRIM(COALESCE(CAST(alt_unit AS TEXT), ''))) END"
                )
                conn.execute(
                    f"""
                    CREATE VIEW v_no_phieu_thep AS
                    SELECT
                        ph.ngay_phieu,
                        ph.so_phieu,
                        ph.so_lenh,
                        ph.du_an,
                        ph.ma_vt,
                        ph.ten_vt,
                        ph.batch,
                        ph.kl_kg,
                        ph.sl_phieu,
                        ROUND(COALESCE(td.sl_da_cap_n, 0.0), 3) AS sl_da_cap,
                        CASE
                            WHEN (ph.sl_phieu - ROUND(COALESCE(td.sl_da_cap_n, 0.0), 3)) > 0.001
                            THEN ROUND(ph.sl_phieu - ROUND(COALESCE(td.sl_da_cap_n, 0.0), 3), 3)
                            ELSE 0.0
                        END AS sl_con_no,
                        ph.dvt,
                        CASE
                            WHEN ROUND(COALESCE(td.sl_da_cap_n, 0.0), 3) <= 0.001 AND ph.sl_phieu > 0.001 THEN 'Chưa cấp'
                            WHEN (ph.sl_phieu - ROUND(COALESCE(td.sl_da_cap_n, 0.0), 3)) > 0.001 THEN 'Còn nợ'
                            ELSE 'Đã cấp đủ'
                        END AS trang_thai_cap,
                        COALESCE(td.vi_tri_xuong, '') AS vi_tri_xuong,
                        COALESCE(td.vi_tri_xuat, '') AS vi_tri_xuat,
                        COALESCE(td.lan_cap_gan_nhat, '') AS lan_cap_gan_nhat,
                        COALESCE(td.lich_su_cap, '') AS lich_su_cap,
                        TRIM(COALESCE(ph._search_norm, '') || ' ' || COALESCE(td._td_norm, '')) AS _search_norm
                    FROM (
                        SELECT
                            {_cid('material_document')} AS so_phieu,
                            COALESCE(NULLIF({_cid('reservation')}, ''), '0') AS so_lenh,
                            {_cid('material')} AS ma_vt,
                            UPPER(TRIM({_cid('batch')})) AS batch,
                            {dvt_norm} AS dvt,
                            MAX(substr(CAST(posting_date AS TEXT), 1, 10)) AS ngay_phieu,
                            MAX(COALESCE(CAST(project_name AS TEXT), '')) AS du_an,
                            MAX(COALESCE(CAST(material_description AS TEXT), '')) AS ten_vt,
                            ROUND(ABS(SUM({_safe_qty('quantity')})), 3) AS kl_kg,
                            ROUND(ABS(SUM({alt_qty_norm})), 3) AS sl_phieu,
                            GROUP_CONCAT(COALESCE(_search_norm, ''), ' ') AS _search_norm
                        FROM gs_thep_thep
                        WHERE COALESCE(CAST(posting_date AS TEXT), '') != 'Posting Date'
                          AND COALESCE(CAST(quantity AS TEXT), '') != 'Quantity'
                          AND TRIM(COALESCE(CAST(material_document AS TEXT), '')) != ''
                          AND ({_safe_qty('quantity')} < 0 OR {_safe_qty('quantity_in_alt_unit')} < 0)
                        GROUP BY
                            {_cid('material_document')},
                            COALESCE(NULLIF({_cid('reservation')}, ''), '0'),
                            {_cid('material')},
                            UPPER(TRIM({_cid('batch')})),
                            {dvt_norm}
                    ) ph
                    LEFT JOIN (
                        SELECT
                            {_cid('so_phieu')} AS so_phieu,
                            COALESCE(NULLIF({_cid('so_lenh')}, ''), '0') AS so_lenh,
                            {_cid('ma_vt')} AS ma_vt,
                            UPPER(TRIM({_cid('quy_cach_batch')})) AS batch,
                            MAX({_safe_qty('sl_da_cap_n')}) AS sl_da_cap_n,
                            MAX(COALESCE(CAST({col_xuong} AS TEXT), '')) AS vi_tri_xuong,
                            MAX(COALESCE(CAST({col_xuat} AS TEXT), '')) AS vi_tri_xuat,
                            MAX(COALESCE(CAST({col_lcgn} AS TEXT), '')) AS lan_cap_gan_nhat,
                            {lich_su_sql} AS lich_su_cap,
                            MAX(COALESCE(_search_norm, '')) AS _td_norm
                        FROM gs_thep_tiendo_db
                        WHERE COALESCE(CAST(so_phieu AS TEXT), '') NOT LIKE 'Material%'
                          AND TRIM(COALESCE(CAST(so_phieu AS TEXT), '')) != ''
                        GROUP BY
                            {_cid('so_phieu')},
                            COALESCE(NULLIF({_cid('so_lenh')}, ''), '0'),
                            {_cid('ma_vt')},
                            UPPER(TRIM({_cid('quy_cach_batch')}))
                    ) td
                      ON ph.so_phieu = td.so_phieu
                     AND ph.so_lenh = td.so_lenh
                     AND ph.ma_vt = td.ma_vt
                     AND ph.batch = td.batch
                    """
                )
                created.append("v_no_phieu_thep")

            # Dọn sạch view/bảng PKL cũ đã gỡ bỏ theo yêu cầu người dùng
            conn.execute("DROP VIEW IF EXISTS v_danh_muc_pkl")
            conn.execute('DROP TABLE IF EXISTS "pkl_danh_muc"')
            conn.execute("DELETE FROM _catalog_tables WHERE table_name = 'pkl_danh_muc'")

            # 11. View v_xuat_hang_tp — Báo cáo Xuất Hàng Thành Phẩm (NMVT)
            conn.execute("DROP VIEW IF EXISTS v_xuat_hang_tp")
            if "xuat_hang_tp" in tables:
                conn.execute(
                    """
                    CREATE VIEW v_xuat_hang_tp AS
                    SELECT
                        ngay_xuat,
                        thang,
                        so_phieu,
                        ma_du_an,
                        du_an,
                        ben_giao,
                        noi_nhan,
                        tai_xe,
                        so_xe,
                        loai_hinh,
                        ma_hang,
                        quy_cach,
                        chieu_dai_mm,
                        dvt,
                        so_luong,
                        kl_don_vi_kg,
                        tong_kl_kg,
                        hang_muc,
                        ghi_chu,
                        link_anh_drive,
                        _search_norm
                    FROM "xuat_hang_tp"
                    """
                )
                created.append("v_xuat_hang_tp")

            if own_conn:
                conn.commit()
            return created
        finally:
            if own_conn:
                conn.close()

    async def _download_via_webapp(self, client: httpx.AsyncClient, item: dict[str, Any]) -> dict[str, Any]:
        """Tải dữ liệu các tab từ Google Apps Script Web App API (?action=info & ?sheet=...) và ghi thành .xlsx."""
        sid = item["sheet_id"]
        webapp_url = str(item.get("webapp_url") or "").strip()
        target_file = GSHEETS_DIR / item["filename"]
        meta_file = GSHEETS_DIR / f"{item['filename']}.meta.json"
        try:
            info_resp = await client.get(webapp_url, params={"action": "info"})
            if info_resp.status_code != 200:
                return {
                    "sheet_id": sid,
                    "label": item.get("label", sid),
                    "updated": False,
                    "cached_available": target_file.exists(),
                    "error": f"Web App HTTP {info_resp.status_code}",
                }
            info_json = info_resp.json()
            if not info_json.get("ok"):
                return {
                    "sheet_id": sid,
                    "label": item.get("label", sid),
                    "updated": False,
                    "cached_available": target_file.exists(),
                    "error": str(info_json.get("error") or "Web App trả về lỗi"),
                }

            allowed = item.get("allowed_tabs") or []
            allowed_norm = {a.strip().lower() for a in allowed} if allowed else None
            sheets_meta = [
                s for s in (info_json.get("sheets") or [])
                if s.get("name") and (allowed_norm is None or s["name"].strip().lower() in allowed_norm)
            ]

            # Kiểm tra nhanh metadata (lastSync + số dòng từng tab) để tránh tải lại ~40MB khi chưa có thay đổi
            sig_obj = {
                "lastSync": info_json.get("lastSync"),
                "tabs": [(s.get("name"), int(s.get("rows") or 0), len(s.get("columns") or [])) for s in sheets_meta],
            }
            sig_str = json.dumps(sig_obj, ensure_ascii=False, sort_keys=True)
            if target_file.exists() and meta_file.exists():
                if meta_file.read_text(encoding="utf-8").strip() == sig_str:
                    return {"sheet_id": sid, "label": item.get("label", sid), "updated": False, "unchanged": True}

            page_size = 5000
            sem = asyncio.Semaphore(3)

            async def _fetch_page(name: str, off: int) -> dict[str, Any]:
                async with sem:
                    last_err: Exception | None = None
                    for attempt in range(2):
                        try:
                            r = await client.get(
                                webapp_url,
                                params={"sheet": name, "limit": page_size, "offset": off},
                                timeout=180.0,
                            )
                            r.raise_for_status()
                            return r.json()
                        except Exception as e:
                            last_err = e
                            if attempt == 0:
                                await asyncio.sleep(2.0)
                    raise last_err  # type: ignore[misc]

            async def _fetch_tab(meta: dict[str, Any]) -> tuple[str, list[str], list[list[Any]]]:
                name = meta["name"]
                total_rows = int(meta.get("rows") or 0)
                cols: list[str] = list(meta.get("columns") or [])
                if total_rows <= 0:
                    return name, cols, []
                offsets = list(range(0, total_rows, page_size))
                pages = await asyncio.gather(*(_fetch_page(name, off) for off in offsets))
                rows_2d: list[list[Any]] = []
                for pg in pages:
                    if not pg.get("ok"):
                        raise RuntimeError(f"Tab {name}: {pg.get('error')}")
                    if not cols and pg.get("columns"):
                        cols = list(pg["columns"])
                    for obj in (pg.get("data") or []):
                        rows_2d.append([obj.get(c, "") for c in cols])
                return name, cols, rows_2d

            tab_results = await asyncio.gather(*(_fetch_tab(m) for m in sheets_meta))

            wb = Workbook(write_only=True)
            for name, cols, rows_2d in tab_results:
                ws = wb.create_sheet(title=name[:31])
                if cols:
                    ws.append(cols)
                for row in rows_2d:
                    ws.append(row)
            tmp_file = target_file.with_suffix(".tmp.xlsx")
            wb.save(tmp_file)
            wb.close()
            tmp_file.replace(target_file)
            meta_file.write_text(sig_str, encoding="utf-8")

            return {
                "sheet_id": sid,
                "label": item.get("label", sid),
                "updated": True,
                "size_kb": round(target_file.stat().st_size / 1024, 1),
            }
        except Exception as exc:
            return {
                "sheet_id": sid,
                "label": item.get("label", sid),
                "updated": False,
                "cached_available": target_file.exists(),
                "error": f"Web App sync error: {type(exc).__name__}: {exc}",
            }

    @staticmethod
    async def _fetch_gsheet_xlsx_bytes(client: httpx.AsyncClient, sheet_id: str) -> tuple[bytes | None, int, str]:
        """Tải .xlsx cho cả Google Sheets gốc (/export?format=xlsx) lẫn file Excel (.xlsx) tải lên Drive mở bằng Google Sheets (uc?export=download)."""
        export_url = f"https://docs.google.com/spreadsheets/d/{sheet_id}/export?format=xlsx"
        resp = await client.get(export_url)
        if resp.status_code == 200 and resp.content.startswith(b"PK\x03\x04"):
            return resp.content, 200, ""

        # Nếu Google trả HTTP 400 (thường là file .xlsx gốc tải lên Google Drive chứ không phải Google Sheet thuần) -> tải trực tiếp qua Drive uc?export=download
        drive_url = f"https://drive.google.com/uc?export=download&id={sheet_id}"
        resp2 = await client.get(drive_url)
        if resp2.status_code == 200 and resp2.content.startswith(b"PK\x03\x04"):
            return resp2.content, 200, ""

        # Một số file lớn trên Drive cần thêm confirm=t
        if resp2.status_code == 200 and b"confirm=" in resp2.content[:4000]:
            resp3 = await client.get(f"https://drive.usercontent.google.com/download?id={sheet_id}&export=download&confirm=t")
            if resp3.status_code == 200 and resp3.content.startswith(b"PK\x03\x04"):
                return resp3.content, 200, ""

        # Fallback OAuth qua rclone (dành cho Google Sheets nội bộ không bật công khai link, VD PKL XUẤT HÀNG NMVT)
        try:
            from app.drive_mirror import DriveMirrorEngine

            rclone_exe = DriveMirrorEngine._find_rclone_exe()
            if rclone_exe:
                with tempfile.TemporaryDirectory() as td:
                    tmp_xlsx = Path(td) / f"{sheet_id}.xlsx"
                    cmd = [
                        str(rclone_exe),
                        "backend",
                        "copyid",
                        "gdrive:",
                        sheet_id,
                        str(tmp_xlsx),
                        "--drive-export-formats",
                        "xlsx",
                    ]
                    proc = await asyncio.to_thread(
                        subprocess.run,
                        cmd,
                        capture_output=True,
                        text=True,
                        timeout=75,
                        creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
                    )
                    if proc.returncode == 0 and tmp_xlsx.exists():
                        raw_bytes = tmp_xlsx.read_bytes()
                        if raw_bytes.startswith(b"PK\x03\x04"):
                            return raw_bytes, 200, ""
        except Exception as exc:
            logger.warning("[GoogleSheets][rclone] Fallback copyid thất bại cho %s: %s", sheet_id, exc)

        if resp.status_code == 200 and not resp.content.startswith(b"PK\x03\x04"):
            return None, 401, "Google Sheets đang ở chế độ Riêng tư (yêu cầu đăng nhập). Vui lòng mở nút 'Chia sẻ' -> chọn 'Bất kỳ ai có đường liên kết (Người xem)'."
        return None, resp.status_code, (
            f"Không thể tải Google Sheets (Mã HTTP {resp.status_code}). "
            "Hãy kiểm tra quyền chia sẻ 'Bất kỳ ai có đường liên kết đều có thể xem' (nếu là file Excel tải lên Drive, thử lưu thành Google Trang tính hoặc tải trực tiếp file .xlsx lên ô bên phải)."
        )

    async def _download_via_gviz_tabs(self, client: httpx.AsyncClient, item: dict[str, Any]) -> dict[str, Any]:
        """Tải dữ liệu trực tiếp theo từng tab qua Google Visualization CSV API (siêu nhẹ ~10KB, luôn lấy bản chỉnh sửa mới nhất kể cả file .xlsx trên Drive)."""
        sid = item["sheet_id"]
        gviz_tabs = item.get("gviz_tabs") or []
        target_file = GSHEETS_DIR / item["filename"]
        try:
            wb = Workbook(write_only=True)
            total_bytes = 0
            for tab in gviz_tabs:
                tname = str(tab.get("name") or "Sheet1")[:31]
                gid = str(tab.get("gid") or "0")
                url = f"https://docs.google.com/spreadsheets/d/{sid}/gviz/tq?tqx=out:csv&gid={gid}"
                r = await client.get(url, timeout=30.0)
                r.raise_for_status()
                csv_text = r.text
                total_bytes += len(r.content)
                reader = csv.reader(io.StringIO(csv_text))
                parsed_rows = list(reader)
                if not parsed_rows:
                    continue
                # Chuẩn hóa tiêu đề gộp 2 tầng của gviz CSV (VD: " C02   NHẬP  ", " XUẤT ", " CÔNG NỢ " -> "C02_NHẬP", "C02_XUẤT", "C02_CÔNG NỢ")
                raw_hdr = parsed_rows[0]
                clean_hdr: list[str] = []
                last_group = ""
                for idx_c, cell in enumerate(raw_hdr):
                    txt = re.sub(r"\s+", " ", str(cell or "")).strip()
                    if idx_c == 0 and "thang" in strip_accents(txt):
                        clean_hdr.append("THÁNG")
                        continue
                    m_grp = re.match(r"^(.+?)\s+(NHẬP|NHAP|XUẤT|XUAT|CÔNG NỢ|CONG NO)$", txt, flags=re.IGNORECASE)
                    if m_grp:
                        last_group = m_grp.group(1).strip()
                        sub = m_grp.group(2).strip().upper()
                        clean_hdr.append(f"{last_group}_{sub}")
                    elif last_group and strip_accents(txt) in {"nhap", "xuat", "cong no"}:
                        clean_hdr.append(f"{last_group}_{txt.upper()}")
                    else:
                        clean_hdr.append(txt)
                ws = wb.create_sheet(title=tname)
                ws.append(clean_hdr)
                for row in parsed_rows[1:]:
                    cleaned_row = []
                    for idx_c, val in enumerate(row):
                        v_str = str(val or "").strip()
                        if idx_c == 0:
                            cleaned_row.append(v_str)
                        else:
                            num = _parse_numeric_value(v_str)
                            cleaned_row.append(num if num is not None else v_str)
                    if any(x not in ("", None) for x in cleaned_row):
                        ws.append(cleaned_row)
            tmp_file = target_file.with_suffix(".tmp.xlsx")
            wb.save(tmp_file)
            wb.close()
            new_bytes = tmp_file.read_bytes()
            old_hash = hashlib.sha256(target_file.read_bytes()).hexdigest() if target_file.exists() else ""
            new_hash = hashlib.sha256(new_bytes).hexdigest()
            changed = old_hash != new_hash
            tmp_file.replace(target_file)
            return {
                "sheet_id": sid,
                "label": item.get("label", sid),
                "updated": changed,
                "size_kb": round(len(new_bytes) / 1024, 1),
            }
        except Exception as exc:
            return {
                "sheet_id": sid,
                "label": item.get("label", sid),
                "updated": False,
                "cached_available": target_file.exists(),
                "error": f"GViz sync error: {type(exc).__name__}: {exc}",
            }

    @staticmethod
    def _parse_diem_danh_date(value: Any) -> str:
        """Chuẩn hóa ngày điểm danh (ưu tiên dd/mm/yyyy) sang ISO YYYY-MM-DD."""
        if value is None:
            return ""
        if isinstance(value, dt.datetime):
            return value.strftime("%Y-%m-%d")
        if isinstance(value, dt.date):
            return value.strftime("%Y-%m-%d")
        if isinstance(value, (int, float)) and math.isfinite(value) and 30000 <= value <= 70000:
            try:
                base = dt.date(1899, 12, 30)
                return (base + dt.timedelta(days=int(value))).strftime("%Y-%m-%d")
            except Exception:
                return ""
        raw = str(value).strip()
        if not raw:
            return ""
        # Số serial Excel dạng chuỗi (VD: "46381", "46381.0")
        if re.fullmatch(r"\d{5}(?:\.0+)?", raw):
            try:
                serial_i = int(float(raw))
                if 30000 <= serial_i <= 70000:
                    return (dt.date(1899, 12, 30) + dt.timedelta(days=serial_i)).strftime("%Y-%m-%d")
            except Exception:
                pass
        # ISO YYYY-MM-DD (có thể kèm giờ)
        m_iso = re.match(r"^(\d{4})[-/](\d{1,2})[-/](\d{1,2})(?:\b|T|\s)", raw)
        if m_iso:
            y, m, d = int(m_iso.group(1)), int(m_iso.group(2)), int(m_iso.group(3))
            try:
                return dt.date(y, m, d).strftime("%Y-%m-%d")
            except ValueError:
                return ""
        # dd/mm/yyyy hoặc dd-mm-yyyy hoặc dd.mm.yyyy (ưu tiên dd/mm-first)
        m_dmy = re.match(r"^(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{2,4})(?:\b|\s|$)", raw)
        if m_dmy:
            d, m, y = int(m_dmy.group(1)), int(m_dmy.group(2)), int(m_dmy.group(3))
            if y < 100:
                y += 2000
            try:
                return dt.date(y, m, d).strftime("%Y-%m-%d")
            except ValueError:
                # Fallback mm/dd/yyyy nếu ngày > 12 ở vị trí thứ 2
                try:
                    return dt.date(y, d, m).strftime("%Y-%m-%d")
                except ValueError:
                    return ""
        # Ngày rút gọn d/m hoặc dd/mm (không năm -> ghép năm hiện tại GMT+7)
        m_dm = re.fullmatch(r"(\d{1,2})[/\-.](\d{1,2})", raw)
        if m_dm:
            d, m = int(m_dm.group(1)), int(m_dm.group(2))
            cur_y = dt.datetime.now(dt.timezone(dt.timedelta(hours=7))).year
            try:
                return dt.date(cur_y, m, d).strftime("%Y-%m-%d")
            except ValueError:
                return ""
        return ""

    @staticmethod
    def _normalize_diem_danh_status(raw: Any) -> str:
        txt = re.sub(r"\s+", " ", str(raw or "")).strip()
        if not txt:
            return ""
        norm = strip_accents(txt).strip().lower()
        if norm in {"di lam", "co mat", "lam viec", "present", "x", "co"} or "di lam" in norm or "co mat" in norm:
            return "Đi làm"
        if (
            norm in {"nghi", "vang", "vang mat", "nghi phep", "nghi che do", "nghi thai san", "phep", "off", "absent", "p", "ts"}
            or norm.startswith("nghi")
            or "vang" in norm
        ):
            return "Nghỉ"
        return txt

    @classmethod
    def _parse_diem_danh_rows(cls, rows: list[tuple[Any, ...]]) -> list[dict[str, str]]:
        """Parse tab ChamCong (Ngày | Mã NV | Họ và tên | Trạng thái | Người hỗ trợ công việc [/ Công việc] | Ghi chú)."""
        if not rows:
            return []
        col_map: dict[str, int] = {
            "ngay": 0,
            "ma_nv": 1,
            "ho_ten": 2,
            "trang_thai": 3,
            "nguoi_ho_tro": 4,
            "cong_viec": -1,
            "ghi_chu": 5,
        }
        start_idx = 0
        for idx, r in enumerate(rows[:5]):
            cells = [strip_accents(str(c or "")).strip().lower() for c in r]
            if any("ngay" in c for c in cells) and any(("trang thai" in c or "ho va ten" in c or "ma nv" in c) for c in cells):
                start_idx = idx + 1
                detected: dict[str, int] = {
                    "ngay": -1,
                    "ma_nv": -1,
                    "ho_ten": -1,
                    "trang_thai": -1,
                    "nguoi_ho_tro": -1,
                    "cong_viec": -1,
                    "ghi_chu": -1,
                }
                for c_idx, c_val in enumerate(cells):
                    if "ngay" in c_val and detected["ngay"] < 0:
                        detected["ngay"] = c_idx
                    elif ("ma nv" in c_val or c_val == "manv" or "ma nhan vien" in c_val) and detected["ma_nv"] < 0:
                        detected["ma_nv"] = c_idx
                    elif ("ho va ten" in c_val or "ho ten" in c_val) and detected["ho_ten"] < 0:
                        detected["ho_ten"] = c_idx
                    elif "trang thai" in c_val and detected["trang_thai"] < 0:
                        detected["trang_thai"] = c_idx
                    elif ("ho tro" in c_val or "lam thay" in c_val) and detected["nguoi_ho_tro"] < 0:
                        detected["nguoi_ho_tro"] = c_idx
                    elif "cong viec" in c_val and detected["cong_viec"] < 0:
                        detected["cong_viec"] = c_idx
                    elif ("ghi chu" in c_val or "ly do" in c_val) and detected["ghi_chu"] < 0:
                        detected["ghi_chu"] = c_idx
                col_map = detected
                break

        def _get(row: tuple[Any, ...], key: str) -> Any:
            i = col_map.get(key, -1)
            return row[i] if 0 <= i < len(row) else ""

        dedup: dict[tuple[str, str], dict[str, str]] = {}
        for r in rows[start_idx:]:
            if not any(v not in (None, "") and str(v).strip() != "" for v in r):
                continue
            ngay = cls._parse_diem_danh_date(_get(r, "ngay"))
            if not ngay:
                continue
            raw_manv = _get(r, "ma_nv")
            ma_nv = re.sub(r"\.0$", "", str(raw_manv if raw_manv is not None else "").strip())
            ho_ten = re.sub(r"\s+", " ", str(_get(r, "ho_ten") or "")).strip()
            if not ma_nv and not ho_ten:
                continue
            trang_thai = cls._normalize_diem_danh_status(_get(r, "trang_thai"))
            nguoi_ho_tro = re.sub(r"\s+", " ", str(_get(r, "nguoi_ho_tro") or "")).strip()
            cong_viec = re.sub(r"\s+", " ", str(_get(r, "cong_viec") or "")).strip()
            ghi_chu = re.sub(r"\s+", " ", str(_get(r, "ghi_chu") or "")).strip()
            # Bỏ dòng trống cả trạng thái, người hỗ trợ và công việc
            if not trang_thai and not nguoi_ho_tro and not cong_viec:
                continue
            search_norm = strip_accents(f"{ngay} {ma_nv} {ho_ten} {trang_thai} {nguoi_ho_tro} {cong_viec} {ghi_chu}")
            # Chống trùng (ngay, ma_nv): ưu tiên giữ dòng cập nhật sau cùng
            dkey = (ngay, ma_nv if ma_nv else strip_accents(ho_ten).strip().lower())
            dedup[dkey] = {
                "ngay": ngay,
                "ma_nv": ma_nv,
                "ho_ten": ho_ten,
                "trang_thai": trang_thai,
                "nguoi_ho_tro": nguoi_ho_tro,
                "cong_viec": cong_viec,
                "ghi_chu": ghi_chu,
                "_search_norm": search_norm,
            }
        return list(dedup.values())

    def _ingest_hr_diem_danh(
        self,
        cur: sqlite3.Cursor,
        rows: list[tuple[Any, ...]],
        now_iso: str,
    ) -> dict[str, Any] | None:
        """Nạp bảng chuẩn hóa hr_diem_danh từ tab ChamCong và đăng ký vào _catalog_tables (tự động đồng bộ AI_CloudCache)."""
        records = self._parse_diem_danh_rows(rows)
        cur.execute('DROP TABLE IF EXISTS "hr_diem_danh"')
        cur.execute(
            """
            CREATE TABLE "hr_diem_danh" (
                _row_id INTEGER PRIMARY KEY AUTOINCREMENT,
                ngay TEXT NOT NULL,
                ma_nv TEXT NOT NULL,
                ho_ten TEXT NOT NULL,
                trang_thai TEXT NOT NULL,
                nguoi_ho_tro TEXT NOT NULL,
                cong_viec TEXT NOT NULL,
                ghi_chu TEXT NOT NULL,
                _search_norm TEXT NOT NULL
            )
            """
        )
        cur.execute('CREATE INDEX IF NOT EXISTS idx_hr_diem_danh_ngay ON "hr_diem_danh"(ngay)')
        cur.execute('CREATE INDEX IF NOT EXISTS idx_hr_diem_danh_manv ON "hr_diem_danh"(ma_nv)')
        if records:
            cur.executemany(
                """
                INSERT INTO "hr_diem_danh" (ngay, ma_nv, ho_ten, trang_thai, nguoi_ho_tro, cong_viec, ghi_chu, _search_norm)
                VALUES (:ngay, :ma_nv, :ho_ten, :trang_thai, :nguoi_ho_tro, :cong_viec, :ghi_chu, :_search_norm)
                """,
                records,
            )
        cols_meta = [
            {"name": "ngay", "type": "TEXT", "label": "Ngày"},
            {"name": "ma_nv", "type": "TEXT", "label": "Mã NV"},
            {"name": "ho_ten", "type": "TEXT", "label": "Họ và tên"},
            {"name": "trang_thai", "type": "TEXT", "label": "Trạng thái"},
            {"name": "nguoi_ho_tro", "type": "TEXT", "label": "Người hỗ trợ công việc"},
            {"name": "cong_viec", "type": "TEXT", "label": "Công việc"},
            {"name": "ghi_chu", "type": "TEXT", "label": "Ghi chú"},
        ]
        cur.execute(
            """
            INSERT OR REPLACE INTO _catalog_tables (table_name, sheet_name, source_file, row_count, columns_json, synced_at)
            VALUES (?, ?, ?, ?, ?, ?)
            """,
            (
                "hr_diem_danh",
                "ChamCong — Báo cáo đi làm hằng ngày",
                "Google Sheets: Báo cáo đi làm hằng ngày",
                len(records),
                json.dumps(cols_meta, ensure_ascii=False),
                now_iso,
            ),
        )
        return {
            "table_name": "hr_diem_danh",
            "sheet_name": "ChamCong — Báo cáo đi làm hằng ngày",
            "row_count": len(records),
        }

    @staticmethod
    def _normalize_pr_status(raw: Any) -> str:
        txt = re.sub(r"\s+", " ", str(raw or "")).strip()
        if not txt:
            return ""
        norm = strip_accents(txt).strip().lower()
        if norm in {"hoan thanh", "done", "ok", "da xong", "xong"} or "hoan thanh" in norm:
            return "Hoàn thành"
        if norm in {"tre", "qua han", "cham", "late", "overdue"} or norm.startswith("tre"):
            return "Trễ"
        if "dang ve" in norm or "dang giao" in norm:
            return "Đang về"
        if "chua ve" in norm or "chua giao" in norm:
            return "Chưa về"
        return txt[:1].upper() + txt[1:]

    @classmethod
    def _parse_theo_doi_pr_rows(cls, rows: list[tuple[Any, ...]]) -> list[dict[str, Any]]:
        """Parse tab `theo dõi PR` (Kho VTP, 19 cột) xử lý ngày hỗn hợp MM/DD & DD/MM, header Số PR bị gõ đè và cột 18 không tiêu đề."""
        from app.hr_v2_engine import parse_mixed_date_column

        if not rows:
            return []
        col_map: dict[str, int] = {
            "stt": 0,
            "ngay_pr": 1,
            "so_pr": 2,
            "du_an": 3,
            "ma_vt": 4,
            "ten_vt": 5,
            "dvt": 6,
            "batch": 7,
            "so_luong_pr": 8,
            "noi_giao_hang": 9,
            "nguoi_de_nghi": 10,
            "nguoi_mua_hang": 11,
            "ghi_chu": 12,
            "sl_ve_chua_po": 13,
            "sl_da_nhap_kho": 14,
            "sl_chua_ve": 15,
            "ngay_kiem_tra": 16,
            "trang_thai": 17,
            "chi_tiet_trang_thai": 18,
        }
        start_idx = 0
        for idx, r in enumerate(rows[:5]):
            cells = [strip_accents(str(c or "")).strip().lower() for c in r]
            if any(("cong trinh" in c or "du an" in c or "ten vat tu" in c or "ten hang" in c) for c in cells) and any(("trang thai" in c or "nguoi mua" in c or "so luong" in c) for c in cells):
                start_idx = idx + 1
                detected: dict[str, int] = {}
                for c_idx, c_val in enumerate(cells):
                    if c_val == "stt" and "stt" not in detected:
                        detected["stt"] = c_idx
                    elif "kiem tra" in c_val and "ngay_kiem_tra" not in detected:
                        detected["ngay_kiem_tra"] = c_idx
                    elif "ngay" in c_val and "ngay_pr" not in detected:
                        detected["ngay_pr"] = c_idx
                    elif (
                        "so pr" in c_val
                        or c_val == "pr"
                        or bool(re.fullmatch(r"17\d{6,10}", c_val))
                    ) and "so_pr" not in detected:
                        detected["so_pr"] = c_idx
                    elif ("cong trinh" in c_val or "du an" in c_val) and "du_an" not in detected:
                        detected["du_an"] = c_idx
                    elif (c_val == "ma" or "ma vt" in c_val or "ma vat tu" in c_val) and "ma_vt" not in detected:
                        detected["ma_vt"] = c_idx
                    elif ("ten vat tu" in c_val or "ten hang" in c_val) and "ten_vt" not in detected:
                        detected["ten_vt"] = c_idx
                    elif (c_val == "dvt" or "don vi" in c_val) and "dvt" not in detected:
                        detected["dvt"] = c_idx
                    elif ("batch" in c_val or "so lo" in c_val or c_val == "lo") and "batch" not in detected:
                        detected["batch"] = c_idx
                    elif (c_val == "so luong" or "sl pr" in c_val) and "so_luong_pr" not in detected:
                        detected["so_luong_pr"] = c_idx
                    elif "noi giao" in c_val and "noi_giao_hang" not in detected:
                        detected["noi_giao_hang"] = c_idx
                    elif ("nguoi dn" in c_val or "nguoi de nghi" in c_val) and "nguoi_de_nghi" not in detected:
                        detected["nguoi_de_nghi"] = c_idx
                    elif "nguoi mua" in c_val and "nguoi_mua_hang" not in detected:
                        detected["nguoi_mua_hang"] = c_idx
                    elif ("note" in c_val or "ghi chu" in c_val) and "ghi_chu" not in detected:
                        detected["ghi_chu"] = c_idx
                    elif "chua po" in c_val and "sl_ve_chua_po" not in detected:
                        detected["sl_ve_chua_po"] = c_idx
                    elif ("da nhap kho" in c_val or "nhap kho" in c_val) and "sl_da_nhap_kho" not in detected:
                        detected["sl_da_nhap_kho"] = c_idx
                    elif "chua ve" in c_val and "sl_chua_ve" not in detected:
                        detected["sl_chua_ve"] = c_idx
                    elif "trang thai" in c_val and "trang_thai" not in detected:
                        detected["trang_thai"] = c_idx
                    elif "chi tiet" in c_val and "chi_tiet_trang_thai" not in detected:
                        detected["chi_tiet_trang_thai"] = c_idx
                # Fallback vị trí cột Số PR (giữa NGÀY và CÔNG TRÌNH) nếu header bị sửa bất ngờ
                if "so_pr" not in detected and "ngay_pr" in detected and "du_an" in detected:
                    if detected["du_an"] == detected["ngay_pr"] + 2:
                        detected["so_pr"] = detected["ngay_pr"] + 1
                # Fallback cột 18 không tiêu đề ngay sau TRẠNG THÁI
                if "chi_tiet_trang_thai" not in detected and "trang_thai" in detected:
                    detected["chi_tiet_trang_thai"] = detected["trang_thai"] + 1
                col_map.update(detected)
                break

        def _get(row: tuple[Any, ...], key: str) -> Any:
            i = col_map.get(key, -1)
            return row[i] if 0 <= i < len(row) else ""

        def _fmt_raw_date(val: Any) -> str:
            if val is None:
                return ""
            if isinstance(val, dt.datetime):
                return val.strftime("%Y-%m-%d")
            if isinstance(val, dt.date):
                return val.strftime("%Y-%m-%d")
            if isinstance(val, (int, float)) and math.isfinite(val) and 30000 <= val <= 70000:
                return (dt.date(1899, 12, 30) + dt.timedelta(days=int(val))).strftime("%Y-%m-%d")
            return str(val).strip()

        def _clean_code(val: Any) -> str:
            if val is None:
                return ""
            s = str(val).strip()
            return re.sub(r"\.0$", "", s)

        def _clean_num(val: Any) -> float:
            n = _parse_numeric_value(val)
            return round(float(n), 3) if n is not None else 0.0

        valid_raw_rows: list[tuple[Any, ...]] = []
        raw_ngay_pr: list[str] = []
        raw_ngay_kt: list[str] = []

        for r in rows[start_idx:]:
            if not any(v not in (None, "") and str(v).strip() != "" for v in r):
                continue
            so_pr = _clean_code(_get(r, "so_pr"))
            ma_vt = _clean_code(_get(r, "ma_vt"))
            ten_vt = re.sub(r"\s+", " ", str(_get(r, "ten_vt") or "")).strip()
            if not so_pr and not ten_vt and not ma_vt:
                continue
            valid_raw_rows.append(r)
            raw_ngay_pr.append(_fmt_raw_date(_get(r, "ngay_pr")))
            raw_ngay_kt.append(_fmt_raw_date(_get(r, "ngay_kiem_tra")))

        parsed_ngay_pr = parse_mixed_date_column(raw_ngay_pr) if raw_ngay_pr else []
        parsed_ngay_kt = parse_mixed_date_column(raw_ngay_kt) if raw_ngay_kt else []

        records: list[dict[str, Any]] = []
        for idx_r, r in enumerate(valid_raw_rows):
            stt = _clean_code(_get(r, "stt"))
            ngay_pr = parsed_ngay_pr[idx_r] if idx_r < len(parsed_ngay_pr) else ""
            so_pr = _clean_code(_get(r, "so_pr"))
            du_an = re.sub(r"\s+", " ", str(_get(r, "du_an") or "")).strip()
            ma_vt = _clean_code(_get(r, "ma_vt"))
            ten_vt = re.sub(r"\s+", " ", str(_get(r, "ten_vt") or "")).strip()
            dvt = re.sub(r"\s+", " ", str(_get(r, "dvt") or "")).strip()
            batch = _clean_code(_get(r, "batch"))
            so_luong_pr = _clean_num(_get(r, "so_luong_pr"))
            noi_giao_hang = re.sub(r"\s+", " ", str(_get(r, "noi_giao_hang") or "")).strip()
            nguoi_de_nghi = re.sub(r"\s+", " ", str(_get(r, "nguoi_de_nghi") or "")).strip()
            nguoi_mua_hang = re.sub(r"\s+", " ", str(_get(r, "nguoi_mua_hang") or "")).strip()
            ghi_chu = re.sub(r"\s+", " ", str(_get(r, "ghi_chu") or "")).strip()
            sl_ve_chua_po = _clean_num(_get(r, "sl_ve_chua_po"))
            sl_da_nhap_kho = _clean_num(_get(r, "sl_da_nhap_kho"))
            sl_chua_ve = _clean_num(_get(r, "sl_chua_ve"))
            ngay_kiem_tra = parsed_ngay_kt[idx_r] if idx_r < len(parsed_ngay_kt) else ""
            trang_thai = cls._normalize_pr_status(_get(r, "trang_thai"))
            chi_tiet_trang_thai = re.sub(r"\s+", " ", str(_get(r, "chi_tiet_trang_thai") or "")).strip()
            search_norm = strip_accents(
                f"{ngay_pr} {so_pr} {du_an} {ma_vt} {ten_vt} {dvt} {batch} "
                f"{noi_giao_hang} {nguoi_de_nghi} {nguoi_mua_hang} {ghi_chu} "
                f"{ngay_kiem_tra} {trang_thai} {chi_tiet_trang_thai}"
            )
            records.append(
                {
                    "stt": stt,
                    "ngay_pr": ngay_pr,
                    "so_pr": so_pr,
                    "du_an": du_an,
                    "ma_vt": ma_vt,
                    "ten_vt": ten_vt,
                    "dvt": dvt,
                    "batch": batch,
                    "so_luong_pr": so_luong_pr,
                    "noi_giao_hang": noi_giao_hang,
                    "nguoi_de_nghi": nguoi_de_nghi,
                    "nguoi_mua_hang": nguoi_mua_hang,
                    "ghi_chu": ghi_chu,
                    "sl_ve_chua_po": sl_ve_chua_po,
                    "sl_da_nhap_kho": sl_da_nhap_kho,
                    "sl_chua_ve": sl_chua_ve,
                    "ngay_kiem_tra": ngay_kiem_tra,
                    "trang_thai": trang_thai,
                    "chi_tiet_trang_thai": chi_tiet_trang_thai,
                    "_search_norm": search_norm,
                }
            )
        return records

    def _ingest_pr_theo_doi(
        self,
        cur: sqlite3.Cursor,
        rows: list[tuple[Any, ...]],
        now_iso: str,
    ) -> dict[str, Any] | None:
        """Nạp bảng chuẩn hóa pr_theo_doi từ tab `theo dõi PR` (Kho VTP) và đăng ký vào _catalog_tables (đồng bộ AI_CloudCache)."""
        records = self._parse_theo_doi_pr_rows(rows)
        cur.execute('DROP TABLE IF EXISTS "pr_theo_doi"')
        cur.execute(
            """
            CREATE TABLE "pr_theo_doi" (
                _row_id INTEGER PRIMARY KEY AUTOINCREMENT,
                stt TEXT NOT NULL,
                ngay_pr TEXT NOT NULL,
                so_pr TEXT NOT NULL,
                du_an TEXT NOT NULL,
                ma_vt TEXT NOT NULL,
                ten_vt TEXT NOT NULL,
                dvt TEXT NOT NULL,
                batch TEXT NOT NULL,
                so_luong_pr REAL NOT NULL,
                noi_giao_hang TEXT NOT NULL,
                nguoi_de_nghi TEXT NOT NULL,
                nguoi_mua_hang TEXT NOT NULL,
                ghi_chu TEXT NOT NULL,
                sl_ve_chua_po REAL NOT NULL,
                sl_da_nhap_kho REAL NOT NULL,
                sl_chua_ve REAL NOT NULL,
                ngay_kiem_tra TEXT NOT NULL,
                trang_thai TEXT NOT NULL,
                chi_tiet_trang_thai TEXT NOT NULL,
                _search_norm TEXT NOT NULL
            )
            """
        )
        cur.execute('CREATE INDEX IF NOT EXISTS idx_pr_theo_doi_sopr ON "pr_theo_doi"(so_pr)')
        cur.execute('CREATE INDEX IF NOT EXISTS idx_pr_theo_doi_mavt ON "pr_theo_doi"(ma_vt)')
        cur.execute('CREATE INDEX IF NOT EXISTS idx_pr_theo_doi_tt ON "pr_theo_doi"(trang_thai)')
        if records:
            cur.executemany(
                """
                INSERT INTO "pr_theo_doi" (
                    stt, ngay_pr, so_pr, du_an, ma_vt, ten_vt, dvt, batch,
                    so_luong_pr, noi_giao_hang, nguoi_de_nghi, nguoi_mua_hang, ghi_chu,
                    sl_ve_chua_po, sl_da_nhap_kho, sl_chua_ve, ngay_kiem_tra,
                    trang_thai, chi_tiet_trang_thai, _search_norm
                ) VALUES (
                    :stt, :ngay_pr, :so_pr, :du_an, :ma_vt, :ten_vt, :dvt, :batch,
                    :so_luong_pr, :noi_giao_hang, :nguoi_de_nghi, :nguoi_mua_hang, :ghi_chu,
                    :sl_ve_chua_po, :sl_da_nhap_kho, :sl_chua_ve, :ngay_kiem_tra,
                    :trang_thai, :chi_tiet_trang_thai, :_search_norm
                )
                """,
                records,
            )
        cols_meta = [
            {"name": "stt", "type": "TEXT", "label": "STT"},
            {"name": "ngay_pr", "type": "TEXT", "label": "Ngày PR"},
            {"name": "so_pr", "type": "TEXT", "label": "Số PR"},
            {"name": "du_an", "type": "TEXT", "label": "Công trình"},
            {"name": "ma_vt", "type": "TEXT", "label": "Mã VT"},
            {"name": "ten_vt", "type": "TEXT", "label": "Tên vật tư"},
            {"name": "dvt", "type": "TEXT", "label": "ĐVT"},
            {"name": "batch", "type": "TEXT", "label": "Batch"},
            {"name": "so_luong_pr", "type": "REAL", "label": "Số lượng PR"},
            {"name": "noi_giao_hang", "type": "TEXT", "label": "Nơi giao hàng"},
            {"name": "nguoi_de_nghi", "type": "TEXT", "label": "Người ĐN"},
            {"name": "nguoi_mua_hang", "type": "TEXT", "label": "Người mua hàng"},
            {"name": "ghi_chu", "type": "TEXT", "label": "Note"},
            {"name": "sl_ve_chua_po", "type": "REAL", "label": "SL đã về VT chưa PO"},
            {"name": "sl_da_nhap_kho", "type": "REAL", "label": "SL đã về VT đã nhập kho"},
            {"name": "sl_chua_ve", "type": "REAL", "label": "SL chưa về"},
            {"name": "ngay_kiem_tra", "type": "TEXT", "label": "Ngày kiểm tra"},
            {"name": "trang_thai", "type": "TEXT", "label": "Trạng thái"},
            {"name": "chi_tiet_trang_thai", "type": "TEXT", "label": "Chi tiết trạng thái"},
        ]
        cur.execute(
            """
            INSERT OR REPLACE INTO _catalog_tables (table_name, sheet_name, source_file, row_count, columns_json, synced_at)
            VALUES (?, ?, ?, ?, ?, ?)
            """,
            (
                "pr_theo_doi",
                "theo dõi PR — KHO VTP LƯƠNG (Kho VTP)",
                "Google Sheets: KHO VTP LƯƠNG (Kho VTP)",
                len(records),
                json.dumps(cols_meta, ensure_ascii=False),
                now_iso,
            ),
        )
        return {
            "table_name": "pr_theo_doi",
            "sheet_name": "theo dõi PR — KHO VTP LƯƠNG (Kho VTP)",
            "row_count": len(records),
        }

    @classmethod
    def _parse_pkl_danh_muc_rows(cls, rows: list[tuple[Any, ...]]) -> list[dict[str, Any]]:
        """Parse tab `DANH MỤC PKL` (Google Sheet PKL XUẤT HÀNG NMVT) chuẩn hóa NFC Unicode & tính sẵn KPI tiến độ xuất."""
        if not rows:
            return []

        start_idx = 0
        for idx, r in enumerate(rows[:5]):
            joined = " ".join(strip_accents(unicodedata.normalize("NFC", str(c or ""))).lower() for c in r[:12])
            if any(k in joined for k in ("ma cong trinh", "ten cong trinh", "ma cau kien", "lenh xuat")):
                start_idx = idx + 1
                break
        if start_idx == 0 and rows:
            first_c0 = strip_accents(str(rows[0][0] or "")).strip().lower()
            if first_c0 in ("stt", "tt"):
                start_idx = 1

        def _nfc_str(val: Any) -> str:
            if val is None:
                return ""
            s = unicodedata.normalize("NFC", str(val))
            return re.sub(r"\s+", " ", s).strip()

        def _nfc_code(val: Any) -> str:
            s = _nfc_str(val)
            return re.sub(r"\.0$", "", s) if s else ""

        def _num(val: Any) -> float:
            n = _parse_numeric_value(val)
            return float(n) if n is not None else 0.0

        records: list[dict[str, Any]] = []
        for raw_r in rows[start_idx:]:
            if not raw_r:
                continue
            r = list(raw_r)
            if len(r) < 18:
                r.extend([None] * (18 - len(r)))

            stt = _nfc_code(r[0])
            ma_cong_trinh = _nfc_code(r[1])
            du_an = _nfc_str(r[2])
            hang_muc = _nfc_str(r[3])
            lenh_xuat = _nfc_str(r[4])
            ma_cau_kien = _nfc_code(r[6])
            quy_cach = _nfc_str(r[7])
            chieu_dai = _nfc_code(r[8])
            sl_can_xuat = round(_num(r[9]), 3)
            kl_rieng_raw = _num(r[10])
            kl_tong_raw = _num(r[11])
            noi_di = _nfc_str(r[12])
            noi_den = _nfc_str(r[13])
            noi_dung = _nfc_str(r[14])
            ghi_chu = _nfc_str(r[15])
            sl_xuat_thuc_te = round(_num(r[16]), 3)
            so_xe = _nfc_code(r[17])

            if not du_an and not ma_cong_trinh and not lenh_xuat and not ma_cau_kien and sl_can_xuat <= 0:
                continue

            # Nếu nguồn CSV làm tròn K nhưng L (KL TỔNG) có phần lẻ với J > 0 và |L/J - K| <= 1.0 -> dùng L/J
            kl_rieng = kl_rieng_raw
            if sl_can_xuat > 0 and kl_tong_raw > 0:
                derived = kl_tong_raw / sl_can_xuat
                if kl_rieng <= 0 or (abs(derived - kl_rieng) <= 1.0 and abs(kl_rieng - round(kl_rieng)) < 1e-9 and abs(derived - round(derived)) > 1e-6):
                    kl_rieng = derived
            kl_rieng_stored = round(kl_rieng, 4)

            kl_can_xuat = round(kl_tong_raw if kl_tong_raw > 0 else sl_can_xuat * kl_rieng, 3)

            if sl_can_xuat > 0 and abs(sl_xuat_thuc_te - sl_can_xuat) < 1e-6:
                kl_xuat_thuc_te = kl_can_xuat
            else:
                kl_xuat_thuc_te = round(sl_xuat_thuc_te * kl_rieng, 3)

            sl_con_lai = round(max(0.0, sl_can_xuat - sl_xuat_thuc_te), 3)
            kl_con_lai = round(max(0.0, kl_can_xuat - kl_xuat_thuc_te), 3)
            sl_xuat_vuot = round(max(0.0, sl_xuat_thuc_te - sl_can_xuat), 3)
            tien_do_pct = round(min(100.0, (sl_xuat_thuc_te * 100.0 / sl_can_xuat)), 2) if sl_can_xuat > 0 else 0.0

            if sl_can_xuat <= 0:
                trang_thai_xuat = "Chưa có SL"
            elif sl_xuat_thuc_te > sl_can_xuat + 1e-6:
                trang_thai_xuat = "Xuất vượt"
            elif abs(sl_xuat_thuc_te - sl_can_xuat) <= 1e-6:
                trang_thai_xuat = "Đã xuất đủ"
            elif sl_xuat_thuc_te > 1e-6:
                trang_thai_xuat = "Đang xuất dở"
            else:
                trang_thai_xuat = "Chưa xuất"

            search_norm = strip_accents(
                f"{ma_cong_trinh} {du_an} {hang_muc} {lenh_xuat} {ma_cau_kien} "
                f"{quy_cach} {noi_di} {noi_den} {noi_dung} {ghi_chu} {so_xe} {trang_thai_xuat}"
            )
            records.append(
                {
                    "stt": stt,
                    "ma_cong_trinh": ma_cong_trinh,
                    "du_an": du_an,
                    "hang_muc": hang_muc,
                    "lenh_xuat": lenh_xuat,
                    "ma_cau_kien": ma_cau_kien,
                    "quy_cach": quy_cach,
                    "chieu_dai": chieu_dai,
                    "sl_can_xuat": sl_can_xuat,
                    "kl_rieng": kl_rieng_stored,
                    "kl_can_xuat": kl_can_xuat,
                    "sl_xuat_thuc_te": sl_xuat_thuc_te,
                    "kl_xuat_thuc_te": kl_xuat_thuc_te,
                    "sl_con_lai": sl_con_lai,
                    "kl_con_lai": kl_con_lai,
                    "sl_xuat_vuot": sl_xuat_vuot,
                    "tien_do_pct": tien_do_pct,
                    "trang_thai_xuat": trang_thai_xuat,
                    "noi_di": noi_di,
                    "noi_den": noi_den,
                    "noi_dung": noi_dung,
                    "ghi_chu": ghi_chu,
                    "so_xe": so_xe,
                    "_search_norm": search_norm,
                }
            )
        return records

    def _ingest_pkl_danh_muc(
        self,
        cur: sqlite3.Cursor,
        rows: list[tuple[Any, ...]],
        now_iso: str,
    ) -> dict[str, Any] | None:
        """Nạp bảng sạch pkl_danh_muc từ tab DANH MỤC PKL (chỉ ghi đè khi đọc được dữ liệu thật để bảo vệ bản CloudCache)."""
        records = self._parse_pkl_danh_muc_rows(rows)
        if not records:
            return None
        cur.execute('DROP TABLE IF EXISTS "pkl_danh_muc"')
        cur.execute(
            """
            CREATE TABLE "pkl_danh_muc" (
                _row_id INTEGER PRIMARY KEY AUTOINCREMENT,
                stt TEXT NOT NULL,
                ma_cong_trinh TEXT NOT NULL,
                du_an TEXT NOT NULL,
                hang_muc TEXT NOT NULL,
                lenh_xuat TEXT NOT NULL,
                ma_cau_kien TEXT NOT NULL,
                quy_cach TEXT NOT NULL,
                chieu_dai TEXT NOT NULL,
                sl_can_xuat REAL NOT NULL,
                kl_rieng REAL NOT NULL,
                kl_can_xuat REAL NOT NULL,
                sl_xuat_thuc_te REAL NOT NULL,
                kl_xuat_thuc_te REAL NOT NULL,
                sl_con_lai REAL NOT NULL,
                kl_con_lai REAL NOT NULL,
                sl_xuat_vuot REAL NOT NULL,
                tien_do_pct REAL NOT NULL,
                trang_thai_xuat TEXT NOT NULL,
                noi_di TEXT NOT NULL,
                noi_den TEXT NOT NULL,
                noi_dung TEXT NOT NULL,
                ghi_chu TEXT NOT NULL,
                so_xe TEXT NOT NULL,
                _search_norm TEXT NOT NULL
            )
            """
        )
        cur.execute('CREATE INDEX IF NOT EXISTS idx_pkl_du_an ON "pkl_danh_muc"(du_an)')
        cur.execute('CREATE INDEX IF NOT EXISTS idx_pkl_lenh_xuat ON "pkl_danh_muc"(lenh_xuat)')
        cur.execute('CREATE INDEX IF NOT EXISTS idx_pkl_ma_ct ON "pkl_danh_muc"(ma_cong_trinh)')
        cur.execute('CREATE INDEX IF NOT EXISTS idx_pkl_trang_thai ON "pkl_danh_muc"(trang_thai_xuat)')
        cur.execute('CREATE INDEX IF NOT EXISTS idx_pkl_search ON "pkl_danh_muc"(_search_norm)')
        cur.executemany(
            """
            INSERT INTO "pkl_danh_muc" (
                stt, ma_cong_trinh, du_an, hang_muc, lenh_xuat, ma_cau_kien,
                quy_cach, chieu_dai, sl_can_xuat, kl_rieng, kl_can_xuat,
                sl_xuat_thuc_te, kl_xuat_thuc_te, sl_con_lai, kl_con_lai,
                sl_xuat_vuot, tien_do_pct, trang_thai_xuat,
                noi_di, noi_den, noi_dung, ghi_chu, so_xe, _search_norm
            ) VALUES (
                :stt, :ma_cong_trinh, :du_an, :hang_muc, :lenh_xuat, :ma_cau_kien,
                :quy_cach, :chieu_dai, :sl_can_xuat, :kl_rieng, :kl_can_xuat,
                :sl_xuat_thuc_te, :kl_xuat_thuc_te, :sl_con_lai, :kl_con_lai,
                :sl_xuat_vuot, :tien_do_pct, :trang_thai_xuat,
                :noi_di, :noi_den, :noi_dung, :ghi_chu, :so_xe, :_search_norm
            )
            """,
            records,
        )
        cols_meta = [
            {"name": "stt", "type": "TEXT", "label": "STT"},
            {"name": "ma_cong_trinh", "type": "TEXT", "label": "Mã công trình"},
            {"name": "du_an", "type": "TEXT", "label": "Dự án"},
            {"name": "hang_muc", "type": "TEXT", "label": "Hạng mục"},
            {"name": "lenh_xuat", "type": "TEXT", "label": "Lệnh xuất"},
            {"name": "ma_cau_kien", "type": "TEXT", "label": "Mã cấu kiện"},
            {"name": "quy_cach", "type": "TEXT", "label": "Quy cách"},
            {"name": "chieu_dai", "type": "TEXT", "label": "Dài"},
            {"name": "sl_can_xuat", "type": "REAL", "label": "SL cần xuất"},
            {"name": "kl_rieng", "type": "REAL", "label": "KL riêng (kg)"},
            {"name": "kl_can_xuat", "type": "REAL", "label": "KL cần xuất (kg)"},
            {"name": "sl_xuat_thuc_te", "type": "REAL", "label": "SL xuất thực tế"},
            {"name": "kl_xuat_thuc_te", "type": "REAL", "label": "KL xuất thực tế (kg)"},
            {"name": "sl_con_lai", "type": "REAL", "label": "SL còn lại"},
            {"name": "kl_con_lai", "type": "REAL", "label": "KL còn lại (kg)"},
            {"name": "sl_xuat_vuot", "type": "REAL", "label": "SL xuất vượt"},
            {"name": "tien_do_pct", "type": "REAL", "label": "Tiến độ (%)"},
            {"name": "trang_thai_xuat", "type": "TEXT", "label": "Trạng thái xuất"},
            {"name": "noi_di", "type": "TEXT", "label": "Nơi đi"},
            {"name": "noi_den", "type": "TEXT", "label": "Nơi đến"},
            {"name": "noi_dung", "type": "TEXT", "label": "Nội dung"},
            {"name": "ghi_chu", "type": "TEXT", "label": "Ghi chú"},
            {"name": "so_xe", "type": "TEXT", "label": "Số xe"},
        ]
        cur.execute(
            """
            INSERT OR REPLACE INTO _catalog_tables (table_name, sheet_name, source_file, row_count, columns_json, synced_at)
            VALUES (?, ?, ?, ?, ?, ?)
            """,
            (
                "pkl_danh_muc",
                "DANH MỤC PKL — PKL XUẤT HÀNG NMVT",
                "Google Sheets: PKL XUẤT HÀNG NMVT",
                len(records),
                json.dumps(cols_meta, ensure_ascii=False),
                now_iso,
            ),
        )
        return {
            "table_name": "pkl_danh_muc",
            "sheet_name": "DANH MỤC PKL — PKL XUẤT HÀNG NMVT",
            "row_count": len(records),
        }

    @classmethod
    def _parse_xuat_hang_tp_rows(cls, rows: list[tuple[Any, ...]]) -> list[dict[str, Any]]:
        """Parse tab `Trang tính1` (Báo cáo Xuất Hàng Thành Phẩm NMVT) chuẩn hóa NFC Unicode & ISO date."""
        if not rows:
            return []

        start_idx = 0
        for idx, r in enumerate(rows[:5]):
            joined = " ".join(strip_accents(unicodedata.normalize("NFC", str(c or ""))).lower() for c in r[:12])
            if "ngay xuat" in joined and ("so phieu" in joined or "du an" in joined or "ma du an" in joined):
                start_idx = idx + 1
                break

        def _nfc_str(val: Any) -> str:
            if val is None:
                return ""
            s = unicodedata.normalize("NFC", str(val))
            return re.sub(r"\s+", " ", s).strip()

        def _nfc_code(val: Any) -> str:
            if val is None:
                return ""
            if isinstance(val, float) and val.is_integer():
                return str(int(val))
            if isinstance(val, int) and not isinstance(val, bool):
                return str(val)
            s = _nfc_str(val)
            return re.sub(r"\.0$", "", s) if s else ""

        def _parse_date_iso(val: Any) -> str:
            if val is None or val == "":
                return ""
            if isinstance(val, dt.datetime):
                return val.strftime("%Y-%m-%d")
            if isinstance(val, dt.date):
                return val.strftime("%Y-%m-%d")
            if isinstance(val, (int, float)) and not isinstance(val, bool) and 20000 <= val <= 80000:
                base = dt.date(1899, 12, 30) + dt.timedelta(days=int(val))
                return base.strftime("%Y-%m-%d")
            s = _nfc_str(val)
            if not s:
                return ""
            m_iso = re.match(r"^(\d{4})[-/](\d{1,2})[-/](\d{1,2})", s)
            if m_iso:
                return f"{int(m_iso.group(1)):04d}-{int(m_iso.group(2)):02d}-{int(m_iso.group(3)):02d}"
            m_dmy = re.match(r"^(\d{1,2})[-/](\d{1,2})[-/](\d{4})", s)
            if m_dmy:
                return f"{int(m_dmy.group(3)):04d}-{int(m_dmy.group(2)):02d}-{int(m_dmy.group(1)):02d}"
            return s

        def _parse_thang(val: Any, fallback_iso: str) -> str:
            if isinstance(val, dt.datetime):
                return val.strftime("%Y-%m")
            if isinstance(val, dt.date):
                return val.strftime("%Y-%m")
            s = _nfc_str(val)
            if s:
                m_ym = re.match(r"^(\d{4})[-/](\d{1,2})$", s)
                if m_ym:
                    return f"{int(m_ym.group(1)):04d}-{int(m_ym.group(2)):02d}"
                m_my = re.match(r"^(\d{1,2})[-/](\d{4})$", s)
                if m_my:
                    return f"{int(m_my.group(2)):04d}-{int(m_my.group(1)):02d}"
                m_iso = re.match(r"^(\d{4})[-/](\d{1,2})[-/]\d{1,2}", s)
                if m_iso:
                    return f"{int(m_iso.group(1)):04d}-{int(m_iso.group(2)):02d}"
                return s
            return fallback_iso[:7] if len(fallback_iso) >= 7 else ""

        def _num(val: Any) -> float | None:
            n = _parse_numeric_value(val)
            return float(n) if n is not None else None

        records: list[dict[str, Any]] = []
        for raw_r in rows[start_idx:]:
            if not raw_r:
                continue
            r = list(raw_r)
            if len(r) < 20:
                r.extend([None] * (20 - len(r)))

            ngay_xuat = _parse_date_iso(r[0])
            thang = _parse_thang(r[1], ngay_xuat)
            so_phieu = _nfc_code(r[2])
            ma_du_an = _nfc_code(r[3])
            du_an = _nfc_str(r[4])
            ben_giao = _nfc_str(r[5])
            noi_nhan = _nfc_str(r[6])
            tai_xe = _nfc_str(r[7])
            so_xe = _nfc_str(r[8])
            loai_hinh = _nfc_str(r[9])
            ma_hang = _nfc_code(r[10])
            quy_cach = _nfc_str(r[11])
            chieu_dai_mm = _nfc_code(r[12])
            dvt_raw = _nfc_str(r[13])
            dvt = "PCS" if dvt_raw.lower() == "pcs" else dvt_raw
            so_luong_n = _num(r[14])
            so_luong = round(so_luong_n, 3) if so_luong_n is not None else 0.0
            kl_dv_n = _num(r[15])
            kl_don_vi_kg = round(kl_dv_n, 3) if kl_dv_n is not None else 0.0
            tong_kl_n = _num(r[16])
            if tong_kl_n is None:
                tong_kl_kg = round(so_luong * kl_don_vi_kg, 3)
            else:
                tong_kl_kg = round(tong_kl_n, 3)
            hang_muc = _nfc_str(r[17])
            ghi_chu = _nfc_str(r[18])
            link_anh_drive = _nfc_str(r[19])

            if not any([ngay_xuat, so_phieu, ma_du_an, du_an, ma_hang]):
                continue

            search_norm = strip_accents(
                f"{ngay_xuat} {thang} {so_phieu} {ma_du_an} {du_an} {ben_giao} {noi_nhan} "
                f"{tai_xe} {so_xe} {loai_hinh} {ma_hang} {quy_cach} {hang_muc} {ghi_chu}"
            ).lower()

            records.append(
                {
                    "ngay_xuat": ngay_xuat,
                    "thang": thang,
                    "so_phieu": so_phieu,
                    "ma_du_an": ma_du_an,
                    "du_an": du_an,
                    "ben_giao": ben_giao,
                    "noi_nhan": noi_nhan,
                    "tai_xe": tai_xe,
                    "so_xe": so_xe,
                    "loai_hinh": loai_hinh,
                    "ma_hang": ma_hang,
                    "quy_cach": quy_cach,
                    "chieu_dai_mm": chieu_dai_mm,
                    "dvt": dvt,
                    "so_luong": so_luong,
                    "kl_don_vi_kg": kl_don_vi_kg,
                    "tong_kl_kg": tong_kl_kg,
                    "hang_muc": hang_muc,
                    "ghi_chu": ghi_chu,
                    "link_anh_drive": link_anh_drive,
                    "_search_norm": search_norm,
                }
            )
        return records

    def _ingest_xuat_hang_tp(
        self,
        cur: sqlite3.Cursor,
        rows: list[tuple[Any, ...]],
        now_iso: str,
    ) -> dict[str, Any] | None:
        """Nạp bảng chuẩn hóa xuat_hang_tp từ Google Sheet Báo cáo Xuất Hàng Thành Phẩm (NMVT)."""
        records = self._parse_xuat_hang_tp_rows(rows)
        cur.execute('DROP TABLE IF EXISTS "xuat_hang_tp"')
        cur.execute(
            """
            CREATE TABLE "xuat_hang_tp" (
                _row_id INTEGER PRIMARY KEY AUTOINCREMENT,
                ngay_xuat TEXT NOT NULL,
                thang TEXT NOT NULL,
                so_phieu TEXT NOT NULL,
                ma_du_an TEXT NOT NULL,
                du_an TEXT NOT NULL,
                ben_giao TEXT NOT NULL,
                noi_nhan TEXT NOT NULL,
                tai_xe TEXT NOT NULL,
                so_xe TEXT NOT NULL,
                loai_hinh TEXT NOT NULL,
                ma_hang TEXT NOT NULL,
                quy_cach TEXT NOT NULL,
                chieu_dai_mm TEXT NOT NULL,
                dvt TEXT NOT NULL,
                so_luong REAL NOT NULL,
                kl_don_vi_kg REAL NOT NULL,
                tong_kl_kg REAL NOT NULL,
                hang_muc TEXT NOT NULL,
                ghi_chu TEXT NOT NULL,
                link_anh_drive TEXT NOT NULL,
                _search_norm TEXT NOT NULL
            )
            """
        )
        cur.execute('CREATE INDEX IF NOT EXISTS idx_xhtp_ngay ON "xuat_hang_tp"(ngay_xuat)')
        cur.execute('CREATE INDEX IF NOT EXISTS idx_xhtp_thang ON "xuat_hang_tp"(thang)')
        cur.execute('CREATE INDEX IF NOT EXISTS idx_xhtp_phieu ON "xuat_hang_tp"(so_phieu)')
        cur.execute('CREATE INDEX IF NOT EXISTS idx_xhtp_du_an ON "xuat_hang_tp"(du_an)')
        cur.execute('CREATE INDEX IF NOT EXISTS idx_xhtp_so_xe ON "xuat_hang_tp"(so_xe)')
        cur.execute('CREATE INDEX IF NOT EXISTS idx_xhtp_search ON "xuat_hang_tp"(_search_norm)')
        if records:
            cur.executemany(
                """
                INSERT INTO "xuat_hang_tp" (
                    ngay_xuat, thang, so_phieu, ma_du_an, du_an, ben_giao, noi_nhan,
                    tai_xe, so_xe, loai_hinh, ma_hang, quy_cach, chieu_dai_mm, dvt,
                    so_luong, kl_don_vi_kg, tong_kl_kg, hang_muc, ghi_chu, link_anh_drive,
                    _search_norm
                ) VALUES (
                    :ngay_xuat, :thang, :so_phieu, :ma_du_an, :du_an, :ben_giao, :noi_nhan,
                    :tai_xe, :so_xe, :loai_hinh, :ma_hang, :quy_cach, :chieu_dai_mm, :dvt,
                    :so_luong, :kl_don_vi_kg, :tong_kl_kg, :hang_muc, :ghi_chu, :link_anh_drive,
                    :_search_norm
                )
                """,
                records,
            )
        cols_meta = [
            {"name": "ngay_xuat", "type": "TEXT", "label": "Ngày xuất"},
            {"name": "thang", "type": "TEXT", "label": "Tháng"},
            {"name": "so_phieu", "type": "TEXT", "label": "Số phiếu"},
            {"name": "ma_du_an", "type": "TEXT", "label": "Mã dự án"},
            {"name": "du_an", "type": "TEXT", "label": "Dự án"},
            {"name": "ben_giao", "type": "TEXT", "label": "Bên giao"},
            {"name": "noi_nhan", "type": "TEXT", "label": "Nơi nhận"},
            {"name": "tai_xe", "type": "TEXT", "label": "Tài xế"},
            {"name": "so_xe", "type": "TEXT", "label": "Số xe"},
            {"name": "loai_hinh", "type": "TEXT", "label": "Loại hình"},
            {"name": "ma_hang", "type": "TEXT", "label": "Mã / Mặt hàng"},
            {"name": "quy_cach", "type": "TEXT", "label": "Quy cách"},
            {"name": "chieu_dai_mm", "type": "TEXT", "label": "Chiều dài (mm)"},
            {"name": "dvt", "type": "TEXT", "label": "ĐVT"},
            {"name": "so_luong", "type": "REAL", "label": "Số lượng"},
            {"name": "kl_don_vi_kg", "type": "REAL", "label": "KL đơn vị (kg)"},
            {"name": "tong_kl_kg", "type": "REAL", "label": "Tổng KL (kg)"},
            {"name": "hang_muc", "type": "TEXT", "label": "Hạng mục"},
            {"name": "ghi_chu", "type": "TEXT", "label": "Ghi chú"},
            {"name": "link_anh_drive", "type": "TEXT", "label": "Link ảnh Drive"},
        ]
        cur.execute(
            """
            INSERT OR REPLACE INTO _catalog_tables (table_name, sheet_name, source_file, row_count, columns_json, synced_at)
            VALUES (?, ?, ?, ?, ?, ?)
            """,
            (
                "xuat_hang_tp",
                "Trang tính1 — Báo cáo Xuất Hàng Thành Phẩm (NMVT)",
                "Google Sheets: Báo cáo Xuất Hàng Thành Phẩm (NMVT)",
                len(records),
                json.dumps(cols_meta, ensure_ascii=False),
                now_iso,
            ),
        )
        return {
            "table_name": "xuat_hang_tp",
            "sheet_name": "Trang tính1 — Báo cáo Xuất Hàng Thành Phẩm (NMVT)",
            "row_count": len(records),
        }

    async def _download_via_csv_tabs(self, client: httpx.AsyncClient, item: dict[str, Any]) -> dict[str, Any]:
        """Tải từng tab Google Sheets qua export?format=csv&gid=...; xử lý êm HTTP 401/403 (sheet chưa bật xem qua link) không crash."""
        sid = item["sheet_id"]
        label = item.get("label", sid)
        csv_tabs = item.get("csv_tabs") or []
        target_file = GSHEETS_DIR / item["filename"]
        try:
            wb = Workbook(write_only=True)
            any_tab_loaded = False
            for tab in csv_tabs:
                tname = str(tab.get("name") or "Sheet1")[:31]
                gid = str(tab.get("gid") or "0")
                url = f"https://docs.google.com/spreadsheets/d/{sid}/export?format=csv&gid={gid}"
                resp = await client.get(url, timeout=30.0)
                ctype = str(resp.headers.get("content-type") or "").lower()
                head_sample = resp.text[:2000].lstrip().lower() if resp.content else ""
                is_private = (
                    resp.status_code in (401, 403)
                    or "text/html" in ctype
                    or head_sample.startswith(("<!doctype html", "<html"))
                    or "accounts.google.com" in head_sample
                )
                if is_private:
                    warn_msg = (
                        f"HTTP {resp.status_code if resp.status_code != 200 else 401}: "
                        f"Google Sheet '{label}' ({sid}) chưa bật quyền 'Bất kỳ ai có đường liên kết đều xem được' — sẽ tự thử lại ở lần đồng bộ sau."
                    )
                    logger.warning("[GoogleSheets][CSV] %s", warn_msg)
                    return {
                        "sheet_id": sid,
                        "label": label,
                        "updated": False,
                        "cached_available": target_file.exists(),
                        "error": warn_msg,
                    }
                if resp.status_code != 200:
                    warn_msg = f"HTTP {resp.status_code} khi tải CSV tab '{tname}' của '{label}' — sẽ thử lại ở lần đồng bộ sau."
                    logger.warning("[GoogleSheets][CSV] %s", warn_msg)
                    return {
                        "sheet_id": sid,
                        "label": label,
                        "updated": False,
                        "cached_available": target_file.exists(),
                        "error": warn_msg,
                    }

                csv_text = resp.content.decode("utf-8-sig", errors="replace")
                reader = csv.reader(io.StringIO(csv_text))
                parsed_rows = list(reader)
                if not parsed_rows:
                    continue
                ws = wb.create_sheet(title=tname)
                for row in parsed_rows:
                    cleaned_row = [str(val or "").strip() for val in row]
                    if any(cleaned_row):
                        ws.append(cleaned_row)
                any_tab_loaded = True

            if not any_tab_loaded:
                return {
                    "sheet_id": sid,
                    "label": label,
                    "updated": False,
                    "cached_available": target_file.exists(),
                    "error": "CSV rỗng (chưa có dữ liệu).",
                }

            tmp_file = target_file.with_suffix(".tmp.xlsx")
            wb.save(tmp_file)
            wb.close()
            new_bytes = tmp_file.read_bytes()
            old_hash = hashlib.sha256(target_file.read_bytes()).hexdigest() if target_file.exists() else ""
            new_hash = hashlib.sha256(new_bytes).hexdigest()
            changed = old_hash != new_hash
            tmp_file.replace(target_file)
            return {
                "sheet_id": sid,
                "label": label,
                "updated": changed,
                "size_kb": round(len(new_bytes) / 1024, 1),
            }
        except Exception as exc:
            logger.warning("[GoogleSheets][CSV] Lỗi tải '%s' (%s): %s: %s", label, sid, type(exc).__name__, exc)
            return {
                "sheet_id": sid,
                "label": label,
                "updated": False,
                "cached_available": target_file.exists(),
                "error": f"CSV sync error: {type(exc).__name__}: {exc}",
            }

    async def _download_single_gsheet(self, client: httpx.AsyncClient, item: dict[str, Any]) -> dict[str, Any]:
        if item.get("csv_tabs"):
            return await self._download_via_csv_tabs(client, item)
        if item.get("gviz_tabs"):
            return await self._download_via_gviz_tabs(client, item)
        if item.get("webapp_url"):
            return await self._download_via_webapp(client, item)
        sid = item["sheet_id"]
        target_file = GSHEETS_DIR / item["filename"]
        try:
            content, status_code, err_msg = await self._fetch_gsheet_xlsx_bytes(client, sid)
            if not content:
                return {
                    "sheet_id": sid,
                    "label": item.get("label", sid),
                    "updated": False,
                    "cached_available": target_file.exists(),
                    "error": err_msg or f"HTTP {status_code} hoặc chưa mở quyền xem qua link",
                }
            new_hash = hashlib.sha256(content).hexdigest()
            old_hash = hashlib.sha256(target_file.read_bytes()).hexdigest() if target_file.exists() else ""
            if new_hash != old_hash:
                target_file.write_bytes(content)
                return {"sheet_id": sid, "label": item.get("label", sid), "updated": True, "size_kb": round(len(content) / 1024, 1)}
            return {"sheet_id": sid, "label": item.get("label", sid), "updated": False, "unchanged": True}
        except Exception as exc:
            return {
                "sheet_id": sid,
                "label": item.get("label", sid),
                "updated": False,
                "cached_available": target_file.exists(),
                "error": str(exc),
            }

    async def sync_registry_from_google_sheet(
        self,
        client: httpx.AsyncClient,
        registry_sheet_id: str = "1fh4bX6T4WcnQgslo38q4rEo4s0VYGKj2R1T3gZkkeOc",
        tab_name: str = "AI_NguonData",
    ) -> int:
        """Đọc danh sách nguồn Google Sheets dùng chung từ tab AI_NguonData (~1KB) để MỌI máy trong phòng kho tự động nhận link mới."""
        url = f"https://docs.google.com/spreadsheets/d/{registry_sheet_id}/gviz/tq?tqx=out:csv&sheet={tab_name}"
        try:
            r = await client.get(url, timeout=12.0)
            if r.status_code != 200 or not r.text.strip():
                return 0
            reader = csv.reader(io.StringIO(r.text))
            rows_raw = list(reader)
            if len(rows_raw) < 2:
                return 0
            headers = [sanitize_identifier(h, fallback=f"col_{i}") for i, h in enumerate(rows_raw[0])]
            items = self.get_google_sheets_config()
            by_id = {it["sheet_id"]: it for it in items}
            changed = 0

            for row in rows_raw[1:]:
                if not any(str(c or "").strip() for c in row):
                    continue
                d = {headers[i]: (row[i].strip() if i < len(row) else "") for i in range(len(headers))}
                raw_link = d.get("link_google_sheet") or d.get("link") or d.get("url") or ""
                m_id = re.search(r"/spreadsheets/d/([a-zA-Z0-9_-]{15,})", raw_link)
                sid = m_id.group(1) if m_id else (raw_link.strip() if re.fullmatch(r"[a-zA-Z0-9_-]{20,}", raw_link.strip()) else "")
                if not sid:
                    continue

                label = d.get("ten_nguon") or d.get("ten") or f"Google Sheets ({sid[:8]})"
                status_norm = strip_accents(d.get("trang_thai") or "Đang áp dụng")
                is_enabled = not any(k in status_norm for k in ("tat", "huy", "xoa", "off", "inactive", "ngung"))

                tabs_raw = (d.get("tab_cho_phep") or "").strip()
                allowed_tabs: list[str] = []
                gviz_tabs: list[dict[str, str]] = []
                if tabs_raw:
                    if tabs_raw.upper().startswith("GVIZ:"):
                        parts = [p.strip() for p in tabs_raw.split(":")]
                        if len(parts) >= 3:
                            gviz_tabs.append({"name": parts[1], "gid": parts[2]})
                    else:
                        allowed_tabs = [t.strip() for t in tabs_raw.split(",") if t.strip()]

                existing = by_id.get(sid)
                if existing is None:
                    if not is_enabled:
                        continue
                    slug = sanitize_identifier(label[:18], fallback=sid[:8])
                    new_it: dict[str, Any] = {
                        "sheet_id": sid,
                        "slug": slug,
                        "label": label,
                        "url": raw_link if raw_link.startswith("http") else f"https://docs.google.com/spreadsheets/d/{sid}/edit",
                        "filename": f"gs_{slug}_{sid[:6]}.xlsx",
                        "enabled": True,
                        "from_registry": True,
                    }
                    if allowed_tabs:
                        new_it["allowed_tabs"] = allowed_tabs
                    if gviz_tabs:
                        new_it["gviz_tabs"] = gviz_tabs
                    items.append(new_it)
                    by_id[sid] = new_it
                    changed += 1
                else:
                    if existing.get("enabled", True) != is_enabled:
                        existing["enabled"] = is_enabled
                        changed += 1
                    if label and existing.get("from_registry") and existing.get("label") != label:
                        existing["label"] = label
                        changed += 1
                    if allowed_tabs and existing.get("allowed_tabs") != allowed_tabs:
                        existing["allowed_tabs"] = allowed_tabs
                        changed += 1
                    if gviz_tabs and existing.get("gviz_tabs") != gviz_tabs:
                        existing["gviz_tabs"] = gviz_tabs
                        changed += 1

            if changed:
                self.save_google_sheets_config(items)
            return changed
        except Exception:
            return 0

    def push_source_to_registry(
        self,
        sheet_id: str,
        label: str,
        url: str,
        allowed_tabs: list[str] | None = None,
        trang_thai: str = "Đang áp dụng",
        webapp_url: str = "https://script.google.com/macros/s/AKfycbwW5EwjhPfL24mSjK4k8jSessvKVuBdyZuduFhukbGtApLYnRjOe9GOPC7eczP-75Qm/exec",
    ) -> dict[str, Any]:
        """Tự động đẩy link Google Sheet mới vừa dán trong app lên tab AI_NguonData qua Apps Script doPost."""
        try:
            payload = {
                "action": "upsert_source",
                "sheet_id": sheet_id,
                "label": label,
                "url": url,
                "allowed_tabs": ", ".join(allowed_tabs or []),
                "trang_thai": trang_thai,
            }
            r = httpx.post(webapp_url, json=payload, timeout=15.0, follow_redirects=True)
            if r.status_code == 200 and r.text.strip().startswith("{"):
                return r.json()
            return {"ok": False, "error": f"HTTP {r.status_code}"}
        except Exception as exc:
            return {"ok": False, "error": str(exc)}

    async def sync_all_google_sheets(self, force_reload: bool = False) -> dict[str, Any]:
        """Tải song song toàn bộ danh sách Google Sheets đã kết nối (tự kéo thêm link mới từ tab AI_NguonData), chỉ ghi đĩa & cập nhật SQLite khi nội dung thực sự thay đổi."""
        ensure_directories()
        async with httpx.AsyncClient(follow_redirects=True, timeout=90.0) as client:
            await self.sync_registry_from_google_sheet(client)
            items = self.get_google_sheets_config()
            enabled_items = [it for it in items if it.get("enabled", True)]
            if not enabled_items:
                return {"synced_count": 0, "updated_files": 0, "results": []}
            results = await asyncio.gather(*(self._download_single_gsheet(client, it) for it in enabled_items))

        now_iso = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        res_by_id = {r["sheet_id"]: r for r in results}
        any_updated = any(r.get("updated") for r in results)

        for it in items:
            r = res_by_id.get(it["sheet_id"])
            if r and not r.get("error"):
                it["last_synced_at"] = now_iso
                it["last_error"] = ""
            elif r and r.get("error"):
                it["last_error"] = r["error"]
        self.save_google_sheets_config(items)

        ingest_res = await asyncio.to_thread(self.ingest_google_sheets_cache, force_reload or any_updated)
        return {
            "synced_at": now_iso,
            "total_configured": len(enabled_items),
            "updated_files": sum(1 for r in results if r.get("updated")),
            "results": results,
            "ingest": ingest_res,
        }

    async def sync_from_google_sheet(self, sheet_url_or_id: str, label: str = "") -> dict[str, Any]:
        """Thêm mới hoặc đồng bộ ngay 1 Google Sheets vào danh sách đa nguồn của KhoAI."""
        sheet_id = extract_google_sheet_id(sheet_url_or_id)
        if not sheet_id:
            raise ValueError("Đường dẫn hoặc ID Google Sheets không hợp lệ. Vui lòng dán link dạng https://docs.google.com/spreadsheets/d/...")

        async with httpx.AsyncClient(follow_redirects=True, timeout=40.0) as client:
            content, _code, err_msg = await self._fetch_gsheet_xlsx_bytes(client, sheet_id)

        if not content:
            raise RuntimeError(err_msg)

        ensure_directories()
        items = self.get_google_sheets_config()
        existing = next((it for it in items if it["sheet_id"] == sheet_id), None)
        now_iso = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        if existing:
            if label.strip():
                existing["label"] = label.strip()
            existing["enabled"] = True
            existing["last_synced_at"] = now_iso
            existing["last_error"] = ""
            target_name = existing["filename"]
        else:
            slug = sanitize_identifier(label.strip() or f"gs_{sheet_id[:8]}", fallback=f"s_{sheet_id[:6]}")[:18]
            target_name = f"gs_{slug}_{sheet_id[:6]}.xlsx"
            existing = {
                "sheet_id": sheet_id,
                "slug": slug,
                "label": label.strip() or f"Google Sheets ({sheet_id[:8]})",
                "url": f"https://docs.google.com/spreadsheets/d/{sheet_id}/edit",
                "filename": target_name,
                "enabled": True,
                "last_synced_at": now_iso,
                "last_error": "",
            }
            items.append(existing)

        (GSHEETS_DIR / target_name).write_bytes(content)
        self.save_google_sheets_config(items)
        ingest_info = self.ingest_google_sheets_cache(force=True)
        self.last_google_sync_status = {
            "success": True,
            "sheet_id": sheet_id,
            "label": existing["label"],
            "saved_as": target_name,
            "synced_at": now_iso,
        }
        return {
            **self.last_google_sync_status,
            "reload": ingest_info,
        }

    def remove_google_sheet(self, sheet_id: str) -> list[dict[str, Any]]:
        items = self.get_google_sheets_config()
        removed = [it for it in items if it["sheet_id"] == sheet_id]
        remaining = [it for it in items if it["sheet_id"] != sheet_id]
        for it in removed:
            (GSHEETS_DIR / it["filename"]).unlink(missing_ok=True)
        self.save_google_sheets_config(remaining)
        self.ingest_google_sheets_cache(force=True)
        return remaining

    def get_catalog(self) -> list[dict[str, Any]]:
        if self._catalog_cache is not None:
            return self._catalog_cache
        if not self.db_path.exists():
            self.reload_all_files()
        conn = self._connect(readonly=True)
        try:
            rows = conn.execute(
                "SELECT table_name, sheet_name, source_file, row_count, columns_json, synced_at FROM _catalog_tables ORDER BY source_file, table_name"
            ).fetchall()
            result = []
            for r in rows:
                result.append(
                    {
                        "table_name": r["table_name"],
                        "sheet_name": r["sheet_name"],
                        "source_file": r["source_file"],
                        "row_count": r["row_count"],
                        "columns": json.loads(r["columns_json"]),
                        "synced_at": r["synced_at"],
                    }
                )
            self._catalog_cache = result
            return result
        finally:
            conn.close()

    def get_compact_schema_prompt(self, max_sample_rows: int = 2) -> str:
        """Tạo sơ đồ SQLite gọn cho LLM, làm nổi bật các bảng Google Sheets / Excel bổ sung mới kèm 1-2 dòng mẫu thật."""
        catalog = self.get_catalog()
        if not catalog:
            return "- Chưa có bảng dữ liệu Excel/Google Sheets nào."

        cache_key = (id(catalog), max_sample_rows)
        if self._compact_schema_cache is not None and self._compact_schema_cache[:2] == cache_key:
            return self._compact_schema_cache[2]

        core_gs_prefixes = tuple(
            f"gs_{sanitize_identifier(item.get('slug') or '', fallback='')}_"
            for item in DEFAULT_GOOGLE_SHEETS
            if item.get("slug")
        )
        core_lan_prefixes = ("lan_bc_", "lan_vp_")
        core_exact = {"hr_nhan_su", "hr_cham_cong", "hr_tang_ca_dk", "hr_diem_danh", "pr_theo_doi", "pkl_danh_muc", "xuat_hang_tp", "kh_du_an", "kh_quy_dinh_tuan", "kh_ke_hoach_tuan", "lan_nhan_su_phong_kho"}

        def _is_core_table(tname: str) -> bool:
            if tname in core_exact:
                return True
            if any(tname.startswith(p) for p in core_gs_prefixes):
                return True
            if any(tname.startswith(p) for p in core_lan_prefixes):
                return True
            return False

        def _fmt_cols(cols: list[dict[str, Any]], max_full: int = 15, head: int = 10, tail: int = 5) -> str:
            if len(cols) <= max_full:
                return ", ".join(c["name"] for c in cols)
            head_c = ", ".join(c["name"] for c in cols[:head])
            tail_c = ", ".join(c["name"] for c in cols[-tail:])
            return f"{head_c}, ... (+{len(cols) - head - tail} cột), {tail_c}"

        dynamic_tables: list[dict[str, Any]] = []
        core_tables: list[dict[str, Any]] = []
        for t in catalog:
            if _is_core_table(t["table_name"]):
                core_tables.append(t)
            else:
                dynamic_tables.append(t)

        lines: list[str] = []

        if dynamic_tables:
            lines.append("#### BẢNG DỮ LIỆU MỚI / GOOGLE SHEETS & EXCEL BỔ SUNG (ƯU TIÊN TRUY VẤN SQL TRỰC TIẾP):")
            conn = self._connect(readonly=True)
            try:
                sample_limit = max(1, min(int(max_sample_rows), 3))
                for t in dynamic_tables:
                    tname = t["table_name"]
                    cols_str = _fmt_cols(t["columns"], max_full=18, head=12, tail=5)
                    src = t.get("source_file", "")
                    sheet_lbl = t.get("sheet_name", "")
                    label_desc = sheet_lbl if (not src or src in sheet_lbl) else f"{sheet_lbl} | {src}"
                    lines.append(f'- `{tname}` ({label_desc}, {t["row_count"]} dòng): [{cols_str}]')

                    # Lấy 1-2 dòng mẫu đại diện (tối đa 6 cột có dữ liệu mỗi dòng) để AI hiểu ngay cấu trúc bảng mới
                    try:
                        raw_samples = conn.execute(f'SELECT * FROM "{tname}" LIMIT ?', (sample_limit * 3,)).fetchall()
                        sample_strs: list[str] = []
                        for r in raw_samples:
                            items: list[str] = []
                            for k, v in dict(r).items():
                                if k in ("_row_id", "_search_norm") or v in (None, ""):
                                    continue
                                v_str = re.sub(r"\s+", " ", str(v)).strip()
                                if not v_str:
                                    continue
                                if len(v_str) > 45:
                                    v_str = v_str[:42] + "..."
                                items.append(f"{k}={v_str}")
                                if len(items) >= 6:
                                    break
                            if items:
                                sample_strs.append("{" + ", ".join(items) + "}")
                            if len(sample_strs) >= sample_limit:
                                break
                        if sample_strs:
                            lines.append(f'  ↳ Mẫu dữ liệu: {" | ".join(sample_strs)}')
                    except Exception:
                        pass
            finally:
                conn.close()

        if core_tables:
            if dynamic_tables:
                lines.append("#### BẢNG HỆ THỐNG CỐT LÕI:")
            for t in core_tables:
                cols_str = _fmt_cols(t["columns"], max_full=15, head=10, tail=5)
                lines.append(f'- `{t["table_name"]}` ({t["sheet_name"]}, {t["row_count"]} dòng): [{cols_str}]')

        result_text = "\n".join(lines) if lines else "- Chưa có Sheet Excel nào."
        self._compact_schema_cache = (cache_key[0], cache_key[1], result_text)
        return result_text
    def list_excel_files(self) -> list[dict[str, Any]]:
        ensure_directories()
        catalog = self.get_catalog()
        sheets_by_file: dict[str, list[dict[str, Any]]] = {}
        for item in catalog:
            sheets_by_file.setdefault(item["source_file"], []).append(
                {
                    "sheet_name": item["sheet_name"],
                    "table_name": item["table_name"],
                    "row_count": item["row_count"],
                    "column_count": len(item["columns"]),
                }
            )
        out: list[dict[str, Any]] = []

        # 1. Danh sách Google Sheets đang kết nối
        for gs in self.get_google_sheets_config():
            if not gs.get("enabled", True):
                continue
            fp = GSHEETS_DIR / gs["filename"]
            if fp.exists():
                stat = fp.stat()
                src_label = f"Google Sheets: {gs['label']}"
                out.append(
                    {
                        "filename": gs["filename"],
                        "display_name": gs["label"],
                        "sheet_id": gs["sheet_id"],
                        "sheet_url": gs.get("url", ""),
                        "size_kb": round(stat.st_size / 1024, 1),
                        "modified_at": dt.datetime.fromtimestamp(stat.st_mtime).strftime("%Y-%m-%d %H:%M:%S"),
                        "is_google_sheet": True,
                        "sheets": sheets_by_file.get(src_label, []),
                    }
                )

        # 2. Danh sách file Excel/CSV cục bộ trong data/excel
        files = sorted(
            [f for f in list(self.excel_dir.glob("*.xlsx")) + list(self.excel_dir.glob("*.csv")) if not f.name.startswith("~$")],
            key=lambda p: p.stat().st_mtime,
            reverse=True,
        )
        for f in files:
            stat = f.stat()
            out.append(
                {
                    "filename": f.name,
                    "display_name": f.name,
                    "size_kb": round(stat.st_size / 1024, 1),
                    "modified_at": dt.datetime.fromtimestamp(stat.st_mtime).strftime("%Y-%m-%d %H:%M:%S"),
                    "is_google_sheet": f.name.startswith("google_sheets_"),
                    "sheets": sheets_by_file.get(f.name, []),
                }
            )
        return out

    def preview_table(self, table_name: str, search: str = "", limit: int = 100) -> dict[str, Any]:
        catalog = {t["table_name"]: t for t in self.get_catalog()}
        if table_name not in catalog:
            raise ValueError(f"Không tìm thấy bảng dữ liệu '{table_name}'.")
        meta = catalog[table_name]
        col_names = [c["name"] for c in meta["columns"]]
        select_cols = ", ".join(f'"{c}"' for c in col_names)

        conn = self._connect(readonly=True)
        try:
            params: list[Any] = []
            where_sql = ""
            if search.strip():
                tokens = tokenize_vn(search)
                clauses = ["_search_norm LIKE ?" for _ in tokens]
                where_sql = "WHERE " + " AND ".join(clauses)
                params.extend(f"%{tok}%" for tok in tokens)

            sql = f'SELECT {select_cols} FROM "{table_name}" {where_sql} LIMIT ?'
            params.append(min(max(1, limit), 500))
            rows = [dict(r) for r in conn.execute(sql, params).fetchall()]
            return {
                "table_name": table_name,
                "sheet_name": meta["sheet_name"],
                "source_file": meta["source_file"],
                "total_rows": meta["row_count"],
                "columns": meta["columns"],
                "rows": rows,
            }
        finally:
            conn.close()
    def _has_table(self, conn: sqlite3.Connection, table_name: str) -> bool:
        row = conn.execute(
            "SELECT 1 FROM _catalog_tables WHERE table_name = ?", (table_name,)
        ).fetchone()
        return row is not None

    def get_dashboard_summary(self, sop_count: int = 0) -> dict[str, Any]:
        """Tính toán các chỉ số KPI tổng quan kho để hiển thị trên Dashboard & cung cấp cho AI."""
        catalog = self.get_catalog()
        conn = self._connect(readonly=True)
        try:
            summary: dict[str, Any] = {
                "synced_at": self.last_sync_at,
                "total_sheets": len(catalog),
                "total_rows_all_sheets": sum(t["row_count"] for t in catalog),
                "sop_documents_count": sop_count,
                "materials": None,
                "slips": None,
                "staff": None,
            }

            gs_tables = [t for t in catalog if t["table_name"].startswith("gs_")]
            summary["google_sheets_connected"] = len([g for g in self.get_google_sheets_config() if g.get("enabled", True)])

            if self._has_table(conn, "vat_tu"):
                try:
                    total_sku = conn.execute('SELECT COUNT(*) FROM "vat_tu"').fetchone()[0]
                    low_stock = conn.execute(
                        'SELECT COUNT(*) FROM "vat_tu" WHERE ton_hien_tai <= ton_toi_thieu OR vn_norm(trang_thai) LIKE "%sap het%" OR vn_norm(trang_thai) LIKE "%nhap gap%"'
                    ).fetchone()[0]
                    urgent_items = [
                        dict(r)
                        for r in conn.execute(
                            'SELECT ma_vt, ten_vt, don_vi, ton_hien_tai, ton_toi_thieu, vi_tri_ke, trang_thai FROM "vat_tu" WHERE ton_hien_tai <= ton_toi_thieu ORDER BY (CAST(ton_hien_tai AS REAL) / CASE WHEN ton_toi_thieu > 0 THEN ton_toi_thieu ELSE 1 END) ASC LIMIT 6'
                        ).fetchall()
                    ]
                    total_value = conn.execute(
                        'SELECT COALESCE(SUM(ton_hien_tai * don_gia_vnd), 0) FROM "vat_tu"'
                    ).fetchone()[0]
                    summary["materials"] = {
                        "total_sku": total_sku,
                        "low_stock_count": low_stock,
                        "total_inventory_value_vnd": total_value,
                        "urgent_items": urgent_items,
                    }
                except sqlite3.Error:
                    pass
            elif gs_tables:
                # Tổng hợp tồn kho thực tế từ các bảng ZMM07, Tồn kho thực tế, Sơ đồ kệ & Thép tận dụng trên 5 Google Sheets
                inv_tables = [
                    t for t in gs_tables
                    if any(k in t["table_name"] for k in ("zmm07", "ton_kho", "tonkho", "thep_tan_dung", "vtpluong_sheet5"))
                ]
                total_stock_rows = sum(t["row_count"] for t in inv_tables)
                blocked_or_alert = 0
                for t in inv_tables:
                    if "zmm07" in t["table_name"] or "tonkho" in t["table_name"]:
                        blk_cols = [c["name"] for c in t["columns"] if "block" in c["name"]]
                        if blk_cols:
                            try:
                                bc = blk_cols[0]
                                blocked_or_alert += conn.execute(
                                    f'SELECT COUNT(*) FROM "{t["table_name"]}" WHERE CAST("{bc}" AS REAL) > 0'
                                ).fetchone()[0]
                            except sqlite3.Error:
                                pass
                summary["materials"] = {
                    "source": "DATA AI Tổng hợp kho + Thép tận dụng",
                    "total_sku": total_stock_rows,
                    "low_stock_count": blocked_or_alert,
                    "inventory_sheets": [{"table": t["table_name"], "sheet": t["sheet_name"], "rows": t["row_count"]} for t in inv_tables],
                }

            if self._has_table(conn, "phieu_kho"):
                total_slips = conn.execute('SELECT COUNT(*) FROM "phieu_kho"').fetchone()[0]
                by_type = [
                    dict(r)
                    for r in conn.execute(
                        'SELECT loai_phieu, COUNT(*) AS so_luong, COALESCE(SUM(tong_gia_tri_vnd), 0) AS tong_gia_tri FROM "phieu_kho" GROUP BY loai_phieu'
                    ).fetchall()
                ]
                by_status = [
                    dict(r)
                    for r in conn.execute(
                        'SELECT trang_thai, COUNT(*) AS so_luong FROM "phieu_kho" GROUP BY trang_thai'
                    ).fetchall()
                ]
                pending_slips = conn.execute(
                    'SELECT COUNT(*) FROM "phieu_kho" WHERE vn_norm(trang_thai) NOT LIKE "%hoan thanh%"'
                ).fetchone()[0]
                recent_slips = [
                    dict(r)
                    for r in conn.execute(
                        'SELECT ma_phieu, loai_phieu, ngay_lap, nguoi_lap, doi_tac_bo_phan, trang_thai FROM "phieu_kho" ORDER BY ngay_lap DESC, gio_lap DESC LIMIT 5'
                    ).fetchall()
                ]
                summary["slips"] = {
                    "total_slips": total_slips,
                    "pending_count": pending_slips,
                    "by_type": by_type,
                    "by_status": by_status,
                    "recent_slips": recent_slips,
                }
            elif gs_tables:
                tx_tables = [
                    t for t in gs_tables
                    if any(k in t["table_name"] for k in ("gs_thep_thep", "giaodich", "mb51", "lich_su_thep", "z93"))
                ]
                plan_tables = [
                    t for t in gs_tables
                    if any(k in t["table_name"] for k in ("kh_giao_hang", "incoming_db", "trang_tinh4"))
                ]
                img_tables = [t for t in gs_tables if "hinhanh" in t["table_name"]]
                summary["slips"] = {
                    "source": "Google Sheets Giao dịch Nhập/Xuất (Thép, Cẩm Ly, MB51 VTP Lương, Lịch sử Thép)",
                    "total_slips": sum(t["row_count"] for t in tx_tables),
                    "pending_count": sum(t["row_count"] for t in plan_tables),
                    "archived_images_pdfs": sum(t["row_count"] for t in img_tables),
                    "by_type": [{"sheet": t["sheet_name"], "rows": t["row_count"]} for t in tx_tables],
                }

            if self._has_table(conn, "hr_nhan_su"):
                total_staff = conn.execute('SELECT COUNT(*) FROM "hr_nhan_su"').fetchone()[0]
                active_now = conn.execute(
                    'SELECT COUNT(*) FROM "hr_nhan_su" WHERE vn_norm(trang_thai_cv) LIKE "%dang di lam%" OR vn_norm(trang_thai_cv) LIKE "%dang lam%"'
                ).fetchone()[0]
                leave_or_off = total_staff - active_now
                summary["staff"] = {
                    "source": "Quản Lý Nhân Sự Phòng Kho (v2.2.0)",
                    "total_staff": total_staff,
                    "active_on_shift": active_now,
                    "by_status": [
                        {"trang_thai_lam_viec": "Đang đi làm", "so_luong": active_now},
                        {"trang_thai_lam_viec": "Nghỉ chế độ / Khác", "so_luong": leave_or_off},
                    ],
                }
            elif self._has_table(conn, "lan_nhan_su_phong_kho"):
                total_staff = conn.execute('SELECT COUNT(*) FROM "lan_nhan_su_phong_kho"').fetchone()[0]
                active_now = conn.execute(
                    'SELECT COUNT(*) FROM "lan_nhan_su_phong_kho" WHERE _search_norm LIKE "%dang lam viec%"'
                ).fetchone()[0]
                resigned = conn.execute(
                    'SELECT COUNT(*) FROM "lan_nhan_su_phong_kho" WHERE _search_norm LIKE "%nghi viec%"'
                ).fetchone()[0]
                summary["staff"] = {
                    "source": "LAN 172.18.100.60 (Hồ sơ Nhân sự Phòng Kho)",
                    "total_staff": total_staff,
                    "active_on_shift": active_now,
                    "by_status": [
                        {"trang_thai_lam_viec": "Đang làm việc", "so_luong": active_now},
                        {"trang_thai_lam_viec": "Nghỉ việc", "so_luong": resigned},
                    ],
                }
            elif self._has_table(conn, "nhan_su_kho"):
                total_staff = conn.execute('SELECT COUNT(*) FROM "nhan_su_kho"').fetchone()[0]
                active_now = conn.execute(
                    'SELECT COUNT(*) FROM "nhan_su_kho" WHERE vn_norm(trang_thai_lam_viec) LIKE "%dang lam%"'
                ).fetchone()[0]
                by_status = [
                    dict(r)
                    for r in conn.execute(
                        'SELECT trang_thai_lam_viec, COUNT(*) AS so_luong FROM "nhan_su_kho" GROUP BY trang_thai_lam_viec'
                    ).fetchall()
                ]
                summary["staff"] = {
                    "total_staff": total_staff,
                    "active_on_shift": active_now,
                    "by_status": by_status,
                }

            return summary
        finally:
            conn.close()
    # -------------------- CÔNG CỤ TRUY VẤN CHO AI AGENT --------------------

    def _search_across_target_tables(
        self,
        conn: sqlite3.Connection,
        target_tables: list[dict[str, Any]],
        tokens: list[str],
        limit_per_table: int = 15,
        newest_first: bool = False,
    ) -> dict[str, Any]:
        color_syns = {
            "trang": ("trang", "whi", "tr-td"),
            "cam": ("cam", "ora"),
            "vang": ("vang", "yel"),
            "xanh": ("xanh", "blu", "grn"),
            "do": ("do", "red"),
        }
        matches_by_sheet: list[dict[str, Any]] = []
        total_matched = 0
        for meta in target_tables:
            tname = meta["table_name"]
            col_names = [c["name"] for c in meta["columns"][:20]]
            if not col_names:
                continue
            select_cols = ", ".join(f'"{c}"' for c in col_names)
            where_parts: list[str] = []
            params: list[Any] = []
            for tok in tokens:
                if tok in color_syns:
                    syns = color_syns[tok]
                    where_parts.append("(" + " OR ".join("_search_norm LIKE ?" for _ in syns) + ")")
                    params.extend(f"%{s}%" for s in syns)
                else:
                    where_parts.append("_search_norm LIKE ?")
                    params.append(f"%{tok}%")
            where_sql = ("WHERE " + " AND ".join(where_parts)) if where_parts else ""
            cnt = conn.execute(f'SELECT COUNT(*) FROM "{tname}" {where_sql}', params).fetchone()[0]
            if cnt > 0:
                total_matched += cnt
                rows = [
                    dict(r)
                    for r in conn.execute(
                        f'SELECT {select_cols} FROM "{tname}" {where_sql} {"ORDER BY _row_id DESC" if newest_first else ""} LIMIT ?',
                        [*params, limit_per_table],
                    ).fetchall()
                ]
                matches_by_sheet.append(
                    {
                        "table_name": tname,
                        "sheet_name": meta["sheet_name"],
                        "total_matched_in_sheet": cnt,
                        "rows": rows,
                    }
                )
        return {
            "matched_count": total_matched,
            "sheets_matched": len(matches_by_sheet),
            "matches_by_sheet": matches_by_sheet,
        }

    def search_materials(
        self,
        keyword: str = "",
        zone: str = "",
        only_low_stock: bool = False,
        limit: int = 25,
    ) -> dict[str, Any]:
        conn = self._connect(readonly=True)
        try:
            if not self._has_table(conn, "vat_tu"):
                catalog = self.get_catalog()
                inv_tables = [
                    t for t in catalog
                    if any(k in t["table_name"] for k in ("zmm07", "ton_kho", "tonkho", "thep_tan_dung", "vtpluong_sheet5", "he_so_quy_doi", "danhmuc"))
                ] or catalog
                if only_low_stock and not keyword.strip() and not zone.strip():
                    # Lấy các lô đang bị Block (Blocked stock > 0) trên ZMM07
                    blocked_results = []
                    for t in inv_tables:
                        blk_cols = [c["name"] for c in t["columns"] if "block" in c["name"]]
                        if blk_cols:
                            bc = blk_cols[0]
                            sel = ", ".join(f'"{c["name"]}"' for c in t["columns"][:14])
                            b_rows = [
                                dict(r)
                                for r in conn.execute(
                                    f'SELECT {sel} FROM "{t["table_name"]}" WHERE CAST("{bc}" AS REAL) > 0 LIMIT ?',
                                    (min(limit, 25),),
                                ).fetchall()
                            ]
                            if b_rows:
                                blocked_results.append({"table_name": t["table_name"], "sheet_name": t["sheet_name"], "blocked_rows": b_rows})
                    return {
                        "source_sheet": "Google Sheets ZMM07 (Các lô đang có Blocked Stock > 0)",
                        "matched_count": sum(len(x["blocked_rows"]) for x in blocked_results),
                        "blocked_inventory": blocked_results,
                    }
                tokens = tokenize_vn(f"{keyword} {zone}".strip())
                return self._search_across_target_tables(conn, inv_tables, tokens, limit_per_table=min(max(5, limit), 25))

            clauses: list[str] = []
            params: list[Any] = []
            if keyword.strip():
                for tok in tokenize_vn(keyword):
                    clauses.append("_search_norm LIKE ?")
                    params.append(f"%{tok}%")
            if zone.strip():
                clauses.append("vn_norm(khu_vuc || ' ' || vi_tri_ke) LIKE ?")
                params.append(f"%{strip_accents(zone)}%")
            if only_low_stock:
                clauses.append(
                    '(ton_hien_tai <= ton_toi_thieu OR vn_norm(trang_thai) LIKE "%sap het%" OR vn_norm(trang_thai) LIKE "%nhap gap%" OR vn_norm(trang_thai) LIKE "%can date%")'
                )

            where_sql = ("WHERE " + " AND ".join(clauses)) if clauses else ""
            sql = f"""
                SELECT ma_vt, ten_vt, nhom_vt, don_vi, ton_hien_tai, ton_toi_thieu, ton_toi_da,
                       vi_tri_ke, khu_vuc, don_gia_vnd, lo_hang, han_su_dung, nha_cung_cap, trang_thai
                FROM "vat_tu"
                {where_sql}
                ORDER BY (CASE WHEN ton_hien_tai <= ton_toi_thieu THEN 0 ELSE 1 END), ma_vt
                LIMIT ?
            """
            params.append(min(max(1, limit), 100))
            items = [dict(r) for r in conn.execute(sql, params).fetchall()]
            return {
                "source_sheet": "Vat_Tu",
                "matched_count": len(items),
                "items": items,
            }
        finally:
            conn.close()
    def query_slips(
        self,
        slip_code: str = "",
        slip_type: str = "",
        status: str = "",
        date_from: str = "",
        date_to: str = "",
        staff_name: str = "",
        partner_or_dept: str = "",
        keyword: str = "",
        limit: int = 30,
    ) -> dict[str, Any]:
        conn = self._connect(readonly=True)
        try:
            if not self._has_table(conn, "phieu_kho"):
                catalog = self.get_catalog()
                tx_tables = [
                    t for t in catalog
                    if any(
                        k in t["table_name"]
                        for k in ("gs_thep_thep", "tiendo", "incoming", "giaodich", "nhap_lieu", "kh_giao_hang", "kehoach_giaohang", "theodoi_capphat", "mb51", "lich_su_thep", "z93")
                    )
                ] or catalog
                combined_q = " ".join(
                    x for x in (slip_code, slip_type, status, date_from, staff_name, partner_or_dept, keyword) if x.strip()
                )
                tokens = tokenize_vn(combined_q)
                return self._search_across_target_tables(conn, tx_tables, tokens, limit_per_table=min(max(5, limit), 20), newest_first=True)

            clauses: list[str] = []
            params: list[Any] = []

            if slip_code.strip():
                clauses.append("vn_norm(ma_phieu) LIKE ?")
                params.append(f"%{strip_accents(slip_code)}%")
            if slip_type.strip():
                clauses.append("vn_norm(loai_phieu) LIKE ?")
                params.append(f"%{strip_accents(slip_type)}%")
            if status.strip():
                clauses.append("vn_norm(trang_thai) LIKE ?")
                params.append(f"%{strip_accents(status)}%")
            if date_from.strip():
                clauses.append("ngay_lap >= ?")
                params.append(date_from.strip())
            if date_to.strip():
                clauses.append("ngay_lap <= ?")
                params.append(date_to.strip())
            if staff_name.strip():
                clauses.append("vn_norm(nguoi_lap || ' ' || nguoi_duyet || ' ' || ma_nv_lap) LIKE ?")
                params.append(f"%{strip_accents(staff_name)}%")
            if partner_or_dept.strip():
                clauses.append("vn_norm(doi_tac_bo_phan || ' ' || khu_vuc_kho) LIKE ?")
                params.append(f"%{strip_accents(partner_or_dept)}%")
            if keyword.strip():
                for tok in tokenize_vn(keyword):
                    clauses.append("_search_norm LIKE ?")
                    params.append(f"%{tok}%")

            where_sql = ("WHERE " + " AND ".join(clauses)) if clauses else ""

            stats_row = conn.execute(
                f'SELECT COUNT(*) AS total_matched, COALESCE(SUM(tong_gia_tri_vnd), 0) AS total_value_vnd FROM "phieu_kho" {where_sql}',
                params,
            ).fetchone()

            breakdown = [
                dict(r)
                for r in conn.execute(
                    f'SELECT loai_phieu, trang_thai, COUNT(*) AS so_luong, COALESCE(SUM(tong_gia_tri_vnd), 0) AS tong_gia_tri_vnd FROM "phieu_kho" {where_sql} GROUP BY loai_phieu, trang_thai',
                    params,
                ).fetchall()
            ]

            slips = [
                dict(r)
                for r in conn.execute(
                    f"""
                    SELECT ma_phieu, loai_phieu, ngay_lap, gio_lap, ma_nv_lap, nguoi_lap,
                           nguoi_duyet, doi_tac_bo_phan, khu_vuc_kho, tong_so_mat_Hang,
                           tong_gia_tri_vnd, trang_thai, ghi_chu
                    FROM "phieu_kho"
                    {where_sql}
                    ORDER BY ngay_lap DESC, gio_lap DESC
                    LIMIT ?
                    """,
                    [*params, min(max(1, limit), 100)],
                ).fetchall()
            ]

            return {
                "source_sheet": "Phieu_Kho",
                "total_matched": stats_row["total_matched"],
                "total_value_vnd": stats_row["total_value_vnd"],
                "breakdown_by_type_and_status": breakdown,
                "slips": slips,
            }
        finally:
            conn.close()
    def get_slip_details(self, slip_code_or_material: str) -> dict[str, Any]:
        """Truy xuất thông tin chi tiết của 1 phiếu kho cụ thể (VD: 4900129627, 1800007596, SL-000001) HOẶC lịch sử các phiếu chứa 1 mã/tên vật tư."""
        conn = self._connect(readonly=True)
        try:
            if not self._has_table(conn, "phieu_kho") and not self._has_table(conn, "chi_tiet_phieu"):
                tokens = tokenize_vn(slip_code_or_material)
                return self._search_across_target_tables(conn, self.get_catalog(), tokens, limit_per_table=20)

            q_norm = strip_accents(slip_code_or_material)
            result: dict[str, Any] = {"source_sheets": ["Phieu_Kho", "Chi_Tiet_Phieu"]}

            if self._has_table(conn, "phieu_kho"):
                header = conn.execute(
                    'SELECT ma_phieu, loai_phieu, ngay_lap, gio_lap, ma_nv_lap, nguoi_lap, nguoi_duyet, doi_tac_bo_phan, khu_vuc_kho, tong_so_mat_hang, tong_gia_tri_vnd, trang_thai, ghi_chu FROM "phieu_kho" WHERE vn_norm(ma_phieu) LIKE ? LIMIT 5',
                    (f"%{q_norm}%",),
                ).fetchall()
                result["slip_headers"] = [dict(r) for r in header]

            if self._has_table(conn, "chi_tiet_phieu"):
                if result.get("slip_headers"):
                    matched_codes = [h["ma_phieu"] for h in result["slip_headers"]]
                    placeholders = ", ".join(["?"] * len(matched_codes))
                    lines = conn.execute(
                        f'SELECT ma_ct, ma_phieu, ma_vt, ten_vt, don_vi, sl_yeu_cau, sl_thuc_te, chenh_lech, vi_tri_ke, lo_hang, tinh_trang_hang, ghi_chu_dong FROM "chi_tiet_phieu" WHERE ma_phieu IN ({placeholders}) ORDER BY ma_phieu, ma_ct',
                        matched_codes,
                    ).fetchall()
                else:
                    tokens = tokenize_vn(slip_code_or_material)
                    clauses = ["ct._search_norm LIKE ?" for _ in tokens] or ["1=1"]
                    where_ct = " AND ".join(clauses)
                    if self._has_table(conn, "phieu_kho"):
                        lines = conn.execute(
                            f"""
                            SELECT ct.ma_ct, ct.ma_phieu, pk.loai_phieu, pk.ngay_lap, pk.nguoi_lap, pk.doi_tac_bo_phan, pk.trang_thai AS trang_thai_phieu,
                                   ct.ma_vt, ct.ten_vt, ct.don_vi, ct.sl_yeu_cau, ct.sl_thuc_te, ct.chenh_lech, ct.vi_tri_ke, ct.lo_hang, ct.tinh_trang_hang, ct.ghi_chu_dong
                            FROM "chi_tiet_phieu" ct
                            LEFT JOIN "phieu_kho" pk ON ct.ma_phieu = pk.ma_phieu
                            WHERE {where_ct}
                            ORDER BY pk.ngay_lap DESC, ct.ma_ct ASC
                            LIMIT 40
                            """,
                            [f"%{t}%" for t in tokens],
                        ).fetchall()
                    else:
                        lines = conn.execute(
                            f'SELECT * FROM "chi_tiet_phieu" ct WHERE {where_ct} LIMIT 40',
                            [f"%{t}%" for t in tokens],
                        ).fetchall()
                result["line_items"] = [dict(r) for r in lines]

            return result
        finally:
            conn.close()
    # (bảng giao dịch, cột ngày, cột số lượng, cột đơn vị, cột mã, cột tên, nhãn kho)
    TX_TABLE_SPECS: tuple[tuple[str, str, str, str, str, str, str], ...] = (
        ("gs_thep_thep", "posting_date", "quantity", "base_unit_of_measure", "material", "material_description", "Kho Thép"),
        ("gs_camly_giaodich", "document_date", "qty_in_unit_of_entry", "unit_of_entry", "material", "material_description", "Kho Khí Dầu VLH"),
        ("gs_vtpluong_mb51", "posting_date", "quantity", "base_unit_of_measure", "material", "material_description", "Kho VTP"),
    )

    @staticmethod
    def _parse_any_date(raw: Any) -> dt.date | None:
        if raw is None:
            return None
        s = str(raw).strip()
        if not s:
            return None
        if re.match(r"^\d{4}-\d{2}-\d{2}", s):
            try:
                return dt.date.fromisoformat(s[:10])
            except ValueError:
                return None
        m = re.match(r"^(\d{1,2})[/.](\d{1,2})[/.](\d{4})", s)
        if m:
            a, b, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
            # Google Sheets định dạng en_US là M/D/YYYY; nếu số đầu > 12 thì là D/M/YYYY
            month, day = (a, b) if a <= 12 else (b, a)
            try:
                return dt.date(y, month, day)
            except ValueError:
                return None
        return None

    def summarize_inventory(self, keyword: str = "") -> dict[str, Any]:
        """Tổng hợp CHÍNH XÁC tổng tồn kho (gộp cả UU + Blocked = tong_ton, kèm số tấm/cây quy đổi và tồn thực tế)."""
        conn = self._connect(readonly=True)
        try:
            tables = {r[0] for r in conn.execute("SELECT name FROM sqlite_master WHERE type IN ('table','view')").fetchall()}
            if "v_ton_kho" not in tables:
                self.ensure_semantic_views()

            kw_sql, kw_params = "", []
            for tok in tokenize_vn(keyword) if keyword.strip() else []:
                kw_sql += " AND _search_norm LIKE ?"
                kw_params.append(f"%{tok}%")

            base = "FROM v_ton_kho WHERE 1=1" + kw_sql

            by_kho = [
                dict(r) for r in conn.execute(
                    f"""SELECT kho, loai_ton, dvt, COUNT(*) AS so_lo,
                               ROUND(SUM(tong_ton), 2) AS tong_ton,
                               ROUND(SUM(so_tam_quy_doi), 2) AS tong_so_quy_doi,
                               MAX(NULLIF(dvt_quy_doi, '')) AS dvt_quy_doi,
                               ROUND(SUM(ton_thuc_te), 2) AS tong_thuc_te
                        {base}
                        GROUP BY kho, loai_ton, dvt
                        ORDER BY tong_ton DESC, tong_thuc_te DESC""",
                    kw_params,
                ).fetchall()
            ]

            by_group = [
                dict(r) for r in conn.execute(
                    f"""SELECT kho, nhom_vt, dvt, COUNT(*) AS so_lo,
                               ROUND(SUM(tong_ton), 2) AS tong_ton,
                               ROUND(SUM(so_tam_quy_doi), 2) AS tong_so_quy_doi,
                               MAX(NULLIF(dvt_quy_doi, '')) AS dvt_quy_doi,
                               ROUND(SUM(ton_thuc_te), 2) AS tong_thuc_te
                        {base} AND nhom_vt IS NOT NULL AND nhom_vt != ''
                        GROUP BY kho, nhom_vt, dvt
                        ORDER BY (SUM(tong_ton) + SUM(ton_thuc_te)) DESC
                        LIMIT 15""",
                    kw_params,
                ).fetchall()
            ]

            top_ton = [
                dict(r) for r in conn.execute(
                    f"""SELECT kho, ma_vt, ten_vt, dvt, COUNT(*) AS so_lo,
                               ROUND(SUM(tong_ton), 2) AS tong_ton,
                               ROUND(SUM(so_tam_quy_doi), 2) AS tong_so_quy_doi,
                               MAX(NULLIF(dvt_quy_doi, '')) AS dvt_quy_doi
                        {base} AND tong_ton > 0
                        GROUP BY kho, ma_vt, ten_vt, dvt
                        ORDER BY tong_ton DESC
                        LIMIT 15""",
                    kw_params,
                ).fetchall()
            ]

            return {
                "bo_loc": keyword or "toàn bộ kho",
                "quy_uoc": "tong_ton = tổng tồn kho (đã cộng gộp cả UU + Blocked), tong_so_quy_doi = tổng số tấm/cây theo ĐVT quy đổi.",
                "tong_theo_kho_va_loai": by_kho,
                "tong_theo_nhom_vat_tu": by_group,
                "top_vat_tu_ton_nhieu_nhat": top_ton,
            }
        finally:
            conn.close()
    def summarize_by_period(self, date_from: str, date_to: str, keyword: str = "") -> dict[str, Any]:
        """Xu hướng / tổng hợp nhập-xuất trong 1 kỳ (YYYY-MM-DD..YYYY-MM-DD) trên CẢ 3 KHO:
        tổng theo ĐVT, chia theo tuần, top vật tư nhập/xuất từng kho và so sánh với kỳ trước cùng độ dài."""
        conn = self._connect(readonly=True)
        try:
            tables = {r[0] for r in conn.execute("SELECT name FROM sqlite_master WHERE type IN ('table','view')").fetchall()}
            if "v_giao_dich" not in tables:
                self.ensure_semantic_views()
            d0 = dt.date.fromisoformat(date_from)
            d1 = dt.date.fromisoformat(date_to)
            span = (d1 - d0).days + 1
            p1 = d0 - dt.timedelta(days=1)
            p0 = p1 - dt.timedelta(days=span - 1)

            kw_sql, kw_params = "", []
            for tok in tokenize_vn(keyword) if keyword.strip() else []:
                kw_sql += " AND _search_norm LIKE ?"
                kw_params.append(f"%{tok}%")

            base = "FROM v_giao_dich WHERE is_main = 1 AND ngay LIKE '20__-__-__%' AND ngay BETWEEN ? AND ?" + kw_sql

            def totals(a: str, b: str) -> dict[tuple, dict]:
                out: dict[tuple, dict] = {}
                for r in conn.execute(
                    f"SELECT kho, loai_gd, dvt, COUNT(*) AS n, ROUND(SUM(ABS(so_luong)),2) AS sl {base} GROUP BY kho, loai_gd, dvt",
                    [a, b, *kw_params],
                ).fetchall():
                    out[(r["kho"], r["loai_gd"], r["dvt"])] = {"so_dong": r["n"], "so_luong": r["sl"]}
                return out

            cur = totals(date_from, date_to)
            prev = totals(p0.isoformat(), p1.isoformat())

            by_kho: dict[str, dict[str, Any]] = {}
            for (kho, loai, dvt), v in cur.items():
                if loai not in ("NHAP", "XUAT"):
                    continue
                k = by_kho.setdefault(kho, {"kho": kho, "nhap": [], "xuat": [], "theo_tuan": [], "top_nhap": [], "top_xuat": []})
                pv = prev.get((kho, loai, dvt), {}).get("so_luong") or 0
                chg = None if not pv else round((v["so_luong"] - pv) / pv * 100, 1)
                k["nhap" if loai == "NHAP" else "xuat"].append({
                    "dvt": dvt, "so_luong": v["so_luong"], "so_dong": v["so_dong"],
                    "ky_truoc": pv, "thay_doi_pct": chg,
                })

            for kho, k in by_kho.items():
                k["nhap"].sort(key=lambda x: -x["so_luong"])
                k["xuat"].sort(key=lambda x: -x["so_luong"])
                weeks = conn.execute(
                    f"""SELECT strftime('%Y-W%W', ngay) AS tuan, MIN(ngay) AS tu, MAX(ngay) AS den, loai_gd, dvt,
                               ROUND(SUM(ABS(so_luong)),2) AS sl
                        {base} AND kho = ? GROUP BY tuan, loai_gd, dvt ORDER BY tuan""",
                    [date_from, date_to, *kw_params, kho],
                ).fetchall()
                wk: dict[str, dict] = {}
                for w in weeks:
                    e = wk.setdefault(w["tuan"], {"tuan": w["tuan"], "tu": w["tu"], "den": w["den"], "nhap": {}, "xuat": {}})
                    e["tu"] = min(e["tu"], w["tu"])
                    e["den"] = max(e["den"], w["den"])
                    e["nhap" if w["loai_gd"] == "NHAP" else "xuat"][w["dvt"]] = w["sl"]
                k["theo_tuan"] = list(wk.values())
                for loai, key in (("NHAP", "top_nhap"), ("XUAT", "top_xuat")):
                    k[key] = [
                        dict(r) for r in conn.execute(
                            f"""SELECT ma_vt, ten_vt, dvt, ROUND(SUM(ABS(so_luong)),2) AS so_luong, COUNT(*) AS so_luot
                                {base} AND kho = ? AND loai_gd = ? GROUP BY ma_vt, ten_vt, dvt
                                ORDER BY so_luong DESC LIMIT 8""",
                            [date_from, date_to, *kw_params, kho, loai],
                        ).fetchall()
                    ]

            return {
                "ky": {"tu": date_from, "den": date_to, "so_ngay": span},
                "ky_so_sanh": {"tu": p0.isoformat(), "den": p1.isoformat()},
                "bo_loc": keyword or None,
                "luu_y": "Số lượng tính theo từng ĐVT (không cộng lẫn kg với cái/lít). thay_doi_pct = % tăng/giảm so với kỳ trước cùng độ dài. Đã bỏ tab phụ NHẬP LIỆU/Z93 để không đếm trùng.",
                "so_kho": len(by_kho),
                "theo_kho": list(by_kho.values()),
            }
        finally:
            conn.close()
    def summarize_by_date(self, date_iso: str, keyword: str = "") -> dict[str, Any]:
        """Tổng hợp CHÍNH XÁC toàn bộ giao dịch NHẬP / XUẤT trong 1 ngày (YYYY-MM-DD) trên tất cả các kho qua View v_giao_dich."""
        conn = self._connect(readonly=True)
        try:
            views = {r[0] for r in conn.execute("SELECT name FROM sqlite_master WHERE type IN ('table','view')").fetchall()}
            if "v_giao_dich" not in views:
                self.ensure_semantic_views()
                views = {r[0] for r in conn.execute("SELECT name FROM sqlite_master WHERE type IN ('table','view')").fetchall()}
            if "v_giao_dich" not in views:
                return {"ngay": date_iso, "theo_kho": [], "tong_so_dong": 0}

            clauses = ["is_main = 1", "ngay LIKE ?"]
            params: list[Any] = [f"{date_iso}%"]
            if keyword.strip():
                for tok in tokenize_vn(keyword):
                    clauses.append("_search_norm LIKE ?")
                    params.append(f"%{tok}%")

            where_sql = " AND ".join(clauses)
            rows = conn.execute(
                f"""
                SELECT kho, sheet, ma_vt, ten_vt, batch, dien_giai, du_an, so_luong, dvt
                FROM v_giao_dich
                WHERE {where_sql}
                """,
                params,
            ).fetchall()

            # Nếu lọc theo từ khóa phụ không khớp dòng nào nhưng ngày đó vẫn có giao dịch -> lấy toàn bộ ngày đó để AI tự lọc/đối chiếu thay vì báo trống
            fallback_all_day = False
            if not rows and keyword.strip():
                rows = conn.execute(
                    """
                    SELECT kho, sheet, ma_vt, ten_vt, batch, dien_giai, du_an, so_luong, dvt
                    FROM v_giao_dich
                    WHERE is_main = 1 AND ngay LIKE ?
                    """,
                    [f"{date_iso}%"],
                ).fetchall()
                if rows:
                    fallback_all_day = True

            by_kho: dict[tuple[str, str], dict[str, Any]] = {}
            by_mat: dict[tuple[str, str, str], dict[str, Any]] = {}
            for r in rows:
                try:
                    q = float(r["so_luong"] or 0)
                except (TypeError, ValueError):
                    continue
                if q == 0:
                    continue
                disp_kho = str(r["kho"] or "")
                key = (disp_kho, str(r["sheet"] or ""))
                bucket = by_kho.setdefault(key, {
                    "kho": key[0],
                    "sheet": key[1],
                    "so_luot_nhap": 0,
                    "so_luot_xuat": 0,
                    "tong_nhap_theo_dvt": {},
                    "tong_xuat_theo_dvt": {},
                    "theo_vat_tu": [],
                })
                unit = str(r["dvt"] or "").strip() or "đvt"
                ma_vt = str(r["ma_vt"] or "").strip()
                if ma_vt.endswith(".0") and ma_vt[:-2].isdigit():
                    ma_vt = ma_vt[:-2]
                ten_vt = str(r["ten_vt"] or "").strip()
                batch_val = str(r["batch"] or "").strip()
                if batch_val.endswith(".0") and batch_val[:-2].isdigit():
                    batch_val = batch_val[:-2]
                target = str(r["du_an"] or "").strip()
                mkey = (key[0], key[1], f"{ma_vt}|{ten_vt}|{batch_val}|{target}|{unit}")
                mrec = by_mat.get(mkey)
                if mrec is None:
                    mrec = {
                        "ma_vt": ma_vt,
                        "ten_vt": ten_vt,
                        "batch": batch_val,
                        "du_an": target,
                        "dvt": unit,
                        "tong_nhap": 0.0,
                        "luot_nhap": 0,
                        "tong_xuat": 0.0,
                        "luot_xuat": 0,
                        "du_an_noi_nhan": [target] if target else [],
                    }
                    by_mat[mkey] = mrec
                    bucket["theo_vat_tu"].append(mrec)

                if target and target not in mrec["du_an_noi_nhan"] and len(mrec["du_an_noi_nhan"]) < 5:
                    mrec["du_an_noi_nhan"].append(target)

                if q > 0:
                    bucket["so_luot_nhap"] += 1
                    bucket["tong_nhap_theo_dvt"][unit] = round(bucket["tong_nhap_theo_dvt"].get(unit, 0.0) + q, 2)
                    mrec["tong_nhap"] = round(mrec["tong_nhap"] + q, 2)
                    mrec["luot_nhap"] += 1
                elif q < 0:
                    bucket["so_luot_xuat"] += 1
                    bucket["tong_xuat_theo_dvt"][unit] = round(bucket["tong_xuat_theo_dvt"].get(unit, 0.0) + abs(q), 2)
                    mrec["tong_xuat"] = round(mrec["tong_xuat"] + abs(q), 2)
                    mrec["luot_xuat"] += 1

            return {
                "ngay": date_iso,
                "bo_loc": None if fallback_all_day else (keyword or None),
                "luu_y": f"Không khớp từ khóa '{keyword}', đã lấy toàn bộ giao dịch ngày {date_iso} để đối chiếu." if fallback_all_day else None,
                "tong_so_dong": len(rows),
                "theo_kho": list(by_kho.values()),
            }
        finally:
            conn.close()
    def summarize_transactions(
        self,
        material_keyword: str,
        month: int | None = None,
        year: int | None = None,
        direction: str = "",
    ) -> dict[str, Any]:
        """Tổng hợp chính xác số lượng NHẬP / XUẤT của 1 mã hoặc tên vật tư trên 3 kho (Thép, Cẩm Ly, VTP Lương).
        Quy ước SAP MB51: số lượng dương = nhập kho, số lượng âm = xuất kho."""
        tokens = tokenize_vn(material_keyword)
        if not tokens:
            return {"error": "Thiếu mã hoặc tên vật tư cần tổng hợp."}
        conn = self._connect(readonly=True)
        try:
            per_kho: list[dict[str, Any]] = []

            # Ưu tiên bảng hợp nhất gs_tonghop_giaodich_nhapxuat nếu đã nạp
            if self._has_table(conn, "gs_tonghop_giaodich_nhapxuat"):
                unified_specs = (
                    ("báo cáo nhập xuất thép", "Thép", "posting_date", "quantity", "base_unit_of_measure", "Kho Thép"),
                    ("KHO CẨM LY", "GiaoDich", "document_date", "qty_in_unit_of_entry", "unit_of_entry", "Kho Khí Dầu VLH"),
                    ("KHO VTP LƯƠNG", "MB51", "posting_date", "quantity", "base_unit_of_measure", "Kho VTP"),
                )
                where = " AND ".join("_search_norm LIKE ?" for _ in tokens)
                tok_params = [f"%{t}%" for t in tokens]
                for src_file, src_sheet, c_date, c_qty, c_unit, kho_label in unified_specs:
                    rows = conn.execute(
                        f'SELECT "{c_date}" AS d, "{c_qty}" AS q, "{c_unit}" AS u, material AS m, '
                        f'material_description AS n, document_header_text AS h '
                        f'FROM "gs_tonghop_giaodich_nhapxuat" '
                        f'WHERE nguon_file = ? AND nguon_sheet = ? AND {where}',
                        [src_file, src_sheet, *tok_params],
                    ).fetchall()
                    agg = {"nhap": 0.0, "xuat": 0.0, "so_dong_nhap": 0, "so_dong_xuat": 0}
                    units: set[str] = set()
                    materials: dict[str, str] = {}
                    latest: list[dict[str, Any]] = []
                    for r in rows:
                        try:
                            qty = float(str(r["q"]).replace(",", ""))
                        except (TypeError, ValueError):
                            continue
                        d = self._parse_any_date(r["d"])
                        if year and (not d or d.year != year):
                            continue
                        if month and (not d or d.month != month):
                            continue
                        if qty >= 0:
                            agg["nhap"] += qty
                            agg["so_dong_nhap"] += 1
                        else:
                            agg["xuat"] += -qty
                            agg["so_dong_xuat"] += 1
                        if r["u"]:
                            units.add(str(r["u"]))
                        if r["m"] is not None:
                            materials[str(r["m"])] = str(r["n"] or "")
                        latest.append({
                            "ngay": d.isoformat() if d else str(r["d"]),
                            "loai": "Nhập" if qty >= 0 else "Xuất",
                            "so_luong": abs(qty),
                            "don_vi": r["u"],
                            "ma_vt": r["m"],
                            "dien_giai": r["h"],
                        })
                    if not latest:
                        continue
                    latest.sort(key=lambda x: x["ngay"], reverse=True)
                    per_kho.append({
                        "kho": kho_label,
                        "tong_nhap": round(agg["nhap"], 3),
                        "tong_xuat": round(agg["xuat"], 3),
                        "so_dong_nhap": agg["so_dong_nhap"],
                        "so_dong_xuat": agg["so_dong_xuat"],
                        "don_vi": ", ".join(sorted(units)),
                        "vat_tu": [{"ma_vt": k, "ten": v} for k, v in list(materials.items())[:5]],
                        "giao_dich_gan_nhat": latest[:8],
                    })
                return {
                    "vat_tu_tim": material_keyword,
                    "thang": month,
                    "nam": year,
                    "chieu": direction or "nhập + xuất",
                    "quy_uoc": "SAP MB51: số lượng dương = nhập, âm = xuất (nguồn: gs_tonghop_giaodich_nhapxuat)",
                    "theo_kho": per_kho,
                }

            for tname, c_date, c_qty, c_unit, c_mat, c_desc, kho_label in self.TX_TABLE_SPECS:
                if not self._has_table(conn, tname):
                    continue
                where = " AND ".join("_search_norm LIKE ?" for _ in tokens)
                rows = conn.execute(
                    f'SELECT "{c_date}" AS d, "{c_qty}" AS q, "{c_unit}" AS u, "{c_mat}" AS m, "{c_desc}" AS n, '
                    f'document_header_text AS h FROM "{tname}" WHERE {where}',
                    [f"%{t}%" for t in tokens],
                ).fetchall()
                agg = {"nhap": 0.0, "xuat": 0.0, "so_dong_nhap": 0, "so_dong_xuat": 0}
                units: set[str] = set()
                materials: dict[str, str] = {}
                latest: list[dict[str, Any]] = []
                for r in rows:
                    try:
                        qty = float(str(r["q"]).replace(",", ""))
                    except (TypeError, ValueError):
                        continue  # bỏ qua dòng tiêu đề lặp lại / dòng rỗng
                    d = self._parse_any_date(r["d"])
                    if year and (not d or d.year != year):
                        continue
                    if month and (not d or d.month != month):
                        continue
                    if qty >= 0:
                        agg["nhap"] += qty
                        agg["so_dong_nhap"] += 1
                    else:
                        agg["xuat"] += -qty
                        agg["so_dong_xuat"] += 1
                    if r["u"]:
                        units.add(str(r["u"]))
                    if r["m"] is not None:
                        materials[str(r["m"])] = str(r["n"] or "")
                    latest.append({
                        "ngay": d.isoformat() if d else str(r["d"]),
                        "loai": "Nhập" if qty >= 0 else "Xuất",
                        "so_luong": abs(qty),
                        "don_vi": r["u"],
                        "ma_vt": r["m"],
                        "dien_giai": r["h"],
                    })
                if not latest:
                    continue
                latest.sort(key=lambda x: x["ngay"], reverse=True)
                per_kho.append({
                    "kho": kho_label,
                    "tong_nhap": round(agg["nhap"], 3),
                    "tong_xuat": round(agg["xuat"], 3),
                    "so_dong_nhap": agg["so_dong_nhap"],
                    "so_dong_xuat": agg["so_dong_xuat"],
                    "don_vi": ", ".join(sorted(units)),
                    "vat_tu": [{"ma_vt": k, "ten": v} for k, v in list(materials.items())[:5]],
                    "giao_dich_gan_nhat": latest[:8],
                })
            return {
                "vat_tu_tim": material_keyword,
                "thang": month,
                "nam": year,
                "chieu": direction or "nhập + xuất",
                "quy_uoc": "SAP MB51: số lượng dương = nhập, âm = xuất",
                "theo_kho": per_kho,
            }
        finally:
            conn.close()
    def get_sheet_memory_rows(self) -> list[dict[str, Any]]:
        """Đọc toàn bộ dòng kiến thức từ tab AI_TriThuc đã đồng bộ về SQLite để hợp nhất 2 chiều."""
        if not self.db_path.exists():
            return []
        conn = self._connect(readonly=True)
        try:
            if not self._has_table(conn, "gs_tonghop_ai_trithuc"):
                return []
            return [dict(r) for r in conn.execute('SELECT * FROM "gs_tonghop_ai_trithuc" LIMIT 500').fetchall()]
        except Exception:
            return []
        finally:
            conn.close()
    def search_images_and_pdfs(self, keyword: str = "", limit: int = 25) -> dict[str, Any]:
        """Tra cứu link Google Drive của Hình ảnh hiện trạng & Chứng từ PDF từ Google Sheets 'Hình ảnh - PDF'."""
        conn = self._connect(readonly=True)
        try:
            catalog = self.get_catalog()
            img_tables = [t for t in catalog if "hinhanh" in t["table_name"] or "pdf" in t["table_name"]]
            if not img_tables:
                return {"matched_count": 0, "matches_by_sheet": []}
            tokens = tokenize_vn(keyword)
            return self._search_across_target_tables(conn, img_tables, tokens, limit_per_table=min(max(5, limit), 40))
        finally:
            conn.close()
    def search_staff(
        self,
        keyword: str = "",
        shift: str = "",
        zone: str = "",
        status: str = "",
    ) -> dict[str, Any]:
        conn = self._connect(readonly=True)
        try:
            # Ưu tiên tra cứu trên bảng Hồ sơ Nhân sự Phòng Kho v2.2.0 (hr_nhan_su, không chứa CCCD/BHXH)
            hr_tbl = "hr_nhan_su" if self._has_table(conn, "hr_nhan_su") else ("lan_nhan_su_phong_kho" if self._has_table(conn, "lan_nhan_su_phong_kho") else "")
            if hr_tbl:
                meta_row = conn.execute(
                    "SELECT columns_json, source_file FROM _catalog_tables WHERE table_name = ?",
                    (hr_tbl,),
                ).fetchone()
                all_cols = [c["name"] for c in json.loads(meta_row["columns_json"])] if meta_row else []
                # Bỏ các cột phụ tách lẻ ngày/tháng/năm sinh hoặc mã lặp để dữ liệu gọn nhẹ, AI đọc cực nhanh trong 1 lượt
                skip_redundant = {"stt", "ma_nv_2", "ngay_sinh_dd", "ngay_sinh_mm", "ngay_sinh_yyyy", "so_ngay_thu_viec"}
                cols = [c for c in all_cols if c not in skip_redundant] or ["*"]
                sel_cols = ", ".join(f'"{c}"' for c in cols) if cols != ["*"] else "*"

                total_all = conn.execute(f'SELECT COUNT(*) FROM "{hr_tbl}"').fetchone()[0]
                total_active = conn.execute(
                    f'SELECT COUNT(*) FROM "{hr_tbl}" WHERE _search_norm LIKE "%dang di lam%" OR _search_norm LIKE "%dang lam%"'
                ).fetchone()[0]

                all_rows = [
                    dict(r)
                    for r in conn.execute(
                        f'SELECT {sel_cols}, "_search_norm" FROM "{hr_tbl}" LIMIT 200'
                    ).fetchall()
                ]

                def _wb_match_all(text_norm: str, toks: list[str]) -> bool:
                    return all(bool(re.search(rf"(?<![a-z0-9]){re.escape(tk)}(?![a-z0-9])", text_norm)) for tk in toks)

                def _matches_staff_row(row_d: dict[str, Any]) -> bool:
                    s_norm = str(row_d.get("_search_norm") or "")
                    if status.strip():
                        st_toks = tokenize_vn(status)
                        st_field = strip_accents(str(row_d.get("tinh_trang") or row_d.get("trang_thai") or s_norm))
                        if not _wb_match_all(st_field, st_toks):
                            return False
                    for extra_f in (shift, zone):
                        if extra_f.strip():
                            if not _wb_match_all(s_norm, tokenize_vn(extra_f)):
                                return False
                    if keyword.strip():
                        kw_norm = strip_accents(keyword).strip()
                        nhom_norm = strip_accents(str(row_d.get("nhom_lao_dong") or ""))
                        if kw_norm in {"van phong", "khoi van phong", "vp"}:
                            return "van phong" in nhom_norm
                        if kw_norm in {"cong nhan", "khoi cong nhan", "cn"}:
                            return "cong nhan" in nhom_norm
                        kw_toks = tokenize_vn(kw_norm)
                        if not kw_toks:
                            return True
                        # Khớp từng trường riêng lẻ theo ranh giới từ (\b) để tránh nhầm 'Anh' trong 'vận hành'/'thành' hoặc ghép chéo cột
                        field_candidates = [
                            strip_accents(str(row_d.get("ho_ten") or "")),
                            strip_accents(str(row_d.get("ma_nv") or "")),
                            nhom_norm,
                            strip_accents(str(row_d.get("chuc_danh") or "")),
                            strip_accents(str(row_d.get("vi_tri_cong_viec") or "")),
                            strip_accents(str(row_d.get("so_dien_thoai") or "")),
                        ]
                        if not any(_wb_match_all(fc, kw_toks) for fc in field_candidates if fc):
                            return False
                    return True

                rows = [
                    {k: v for k, v in r.items() if k != "_search_norm"}
                    for r in all_rows
                    if _matches_staff_row(r)
                ][:60]
                return {
                    "source_sheet": f"lan_nhan_su_phong_kho ({meta_row['source_file'] if meta_row else 'LAN 172.18.100.60'})",
                    "total_hr_records": total_all,
                    "active_working_count": total_active,
                    "resigned_count": total_all - total_active,
                    "matched_count": len(rows),
                    "staff": rows,
                }

            if not self._has_table(conn, "nhan_su_kho"):
                return self.fuzzy_search_all_sheets(keyword or shift or zone or "nhan su")

            clauses: list[str] = []
            params: list[Any] = []
            if keyword.strip():
                for tok in tokenize_vn(keyword):
                    clauses.append("_search_norm LIKE ?")
                    params.append(f"%{tok}%")
            if shift.strip():
                clauses.append("vn_norm(ca_lam_viec_hom_nay) LIKE ?")
                params.append(f"%{strip_accents(shift)}%")
            if zone.strip():
                clauses.append("vn_norm(khu_vuc_phu_trach) LIKE ?")
                params.append(f"%{strip_accents(zone)}%")
            if status.strip():
                clauses.append("vn_norm(trang_thai_lam_viec) LIKE ?")
                params.append(f"%{strip_accents(status)}%")

            where_sql = ("WHERE " + " AND ".join(clauses)) if clauses else ""
            staff_rows = [
                dict(r)
                for r in conn.execute(
                    f"""
                    SELECT ma_nv, ho_ten, chuc_vu, khu_vuc_phu_trach, ca_lam_viec_hom_nay,
                           so_dien_thoai, so_noi_bo, email, chung_chi_nghiep_vu,
                           trang_thai_lam_viec, ghi_chu
                    FROM "nhan_su_kho"
                    {where_sql}
                    ORDER BY ma_nv
                    """,
                    params,
                ).fetchall()
            ]

            if self._has_table(conn, "phieu_kho") and staff_rows:
                slip_counts = {
                    r["ma_nv_lap"]: r["cnt"]
                    for r in conn.execute(
                        'SELECT ma_nv_lap, COUNT(*) AS cnt FROM "phieu_kho" GROUP BY ma_nv_lap'
                    ).fetchall()
                }
                for st in staff_rows:
                    st["so_phieu_da_lap"] = slip_counts.get(st["ma_nv"], 0)

            return {
                "source_sheet": "Nhan_Su_Kho",
                "matched_count": len(staff_rows),
                "staff": staff_rows,
            }
        finally:
            conn.close()
    def fuzzy_search_all_sheets(self, query: str, limit_per_sheet: int = 10) -> dict[str, Any]:
        """Tìm kiếm không dấu trên TẤT CẢ các Sheet Excel/Google Sheets đã nạp (hỗ trợ cả file tùy chỉnh bất kỳ)."""
        catalog = self.get_catalog()
        tokens = tokenize_vn(query)
        if not tokens:
            return {"query": query, "matches_by_sheet": []}

        conn = self._connect(readonly=True)
        try:
            matches_by_sheet = []
            for meta in catalog:
                tname = meta["table_name"]
                col_names = [c["name"] for c in meta["columns"]]
                select_cols = ", ".join(f'"{c}"' for c in col_names)
                where_sql = " AND ".join(["_search_norm LIKE ?" for _ in tokens])
                params = [f"%{tok}%" for tok in tokens]
                params.append(min(max(1, limit_per_sheet), 30))

                rows = [
                    dict(r)
                    for r in conn.execute(
                        f'SELECT {select_cols} FROM "{tname}" WHERE {where_sql} LIMIT ?',
                        params,
                    ).fetchall()
                ]
                if rows:
                    matches_by_sheet.append(
                        {
                            "table_name": tname,
                            "sheet_name": meta["sheet_name"],
                            "source_file": meta["source_file"],
                            "matched_rows": rows,
                        }
                    )
            return {
                "query": query,
                "sheets_matched": len(matches_by_sheet),
                "matches_by_sheet": matches_by_sheet,
            }
        finally:
            conn.close()
    def save_sap_result_table(self, tcode: str, columns: list[str], rows: list[dict[str, Any]]) -> str | None:
        """Lưu kết quả vừa trích xuất từ SAP GUI thành bảng SQLite sap_<tcode> để AI và người dùng lọc/tính toán tức thì."""
        if not columns or not rows:
            return None
        with self._lock:
            tname = f"sap_{sanitize_identifier(tcode, fallback='report')}"
            conn = self._connect(readonly=False)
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
                cur.execute(f'DROP TABLE IF EXISTS "{tname}"')

                col_defs: list[dict[str, str]] = []
                used_cols: set[str] = {"_row_id", "_search_norm"}
                for idx, orig_col in enumerate(columns):
                    c_clean = sanitize_identifier(orig_col, fallback=f"col_{idx + 1}")
                    c_sql = c_clean
                    sfx = 2
                    while c_sql in used_cols:
                        c_sql = f"{c_clean}_{sfx}"
                        sfx += 1
                    used_cols.add(c_sql)
                    sample_vals = [r.get(orig_col) for r in rows[:100]]
                    c_type = _infer_sqlite_type(sample_vals)
                    col_defs.append({
                        "name": c_sql,
                        "original_name": orig_col,
                        "type": c_type,
                    })

                cols_ddl = ", ".join(f'"{c["name"]}" {c["type"]}' for c in col_defs)
                cur.execute(
                    f'CREATE TABLE "{tname}" (_row_id INTEGER PRIMARY KEY AUTOINCREMENT, {cols_ddl}, "_search_norm" TEXT)'
                )
                placeholders = ", ".join(["?"] * (len(col_defs) + 1))
                insert_cols = ", ".join([f'"{c["name"]}"' for c in col_defs] + ['"_search_norm"'])
                insert_sql = f'INSERT INTO "{tname}" ({insert_cols}) VALUES ({placeholders})'

                batch: list[tuple[Any, ...]] = []
                for r in rows:
                    conv_row: list[Any] = []
                    norm_parts: list[str] = []
                    for c_meta in col_defs:
                        raw_v = r.get(c_meta["original_name"])
                        cv = _convert_value(raw_v, c_meta["type"])
                        conv_row.append(cv)
                        if cv is not None:
                            norm_parts.append(strip_accents(str(cv)))
                    conv_row.append(" | ".join(norm_parts))
                    batch.append(tuple(conv_row))

                if batch:
                    cur.executemany(insert_sql, batch)
                cur.execute(f'CREATE INDEX IF NOT EXISTS "idx_{tname}_norm" ON "{tname}"("_search_norm")')

                now_iso = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                cur.execute(
                    """
                    INSERT OR REPLACE INTO _catalog_tables (table_name, sheet_name, source_file, row_count, columns_json, synced_at)
                    VALUES (?, ?, ?, ?, ?, ?)
                    """,
                    (
                        tname,
                        f"SAP {tcode.upper()}",
                        "SAP Live GUI",
                        len(batch),
                        json.dumps(col_defs, ensure_ascii=False),
                        now_iso,
                    ),
                )
                conn.commit()
                self._catalog_cache = None
                self.last_sync_at = now_iso
                return tname
            finally:
                conn.close()

    def execute_readonly_sql(self, sql_query: str) -> dict[str, Any]:
        """Thực thi câu lệnh SQL SELECT chỉ đọc trên SQLite để tính toán thống kê, đếm phiếu, tổng giá trị, JOIN bảng."""
        cleaned = sql_query.strip().rstrip(";")
        first_word = cleaned.split(None, 1)[0].upper() if cleaned else ""
        if first_word not in {"SELECT", "WITH"}:
            return {
                "error": "Chỉ cho phép câu lệnh truy vấn đọc dữ liệu (SELECT hoặc WITH).",
            }
        forbidden = re.search(
            r"\b(INSERT|UPDATE|DELETE|DROP|ALTER|CREATE|ATTACH|DETACH|PRAGMA|REPLACE\s+INTO|OR\s+REPLACE)\b",
            cleaned,
            flags=re.IGNORECASE,
        )
        if forbidden:
            return {
                "error": f"Từ khóa không được phép trong truy vấn chỉ đọc: {forbidden.group(1)}",
            }

        conn = self._connect(readonly=True)
        try:
            cur = conn.execute(cleaned)
            rows = [dict(r) for r in cur.fetchmany(150)]
            res_out: dict[str, Any] = {
                "sql": cleaned,
                "returned_rows": len(rows),
                "rows": rows,
            }
            # Tự chẩn đoán khi truy vấn trả về 0 dòng: đính kèm cấu trúc cột + dòng đầu/cuối + giá trị distinct mẫu để AI tự sửa ngay trong 1 lượt
            if not rows:
                tbl_matches = re.findall(r'\b(?:FROM|JOIN)\s+["`\[]?([a-zA-Z_][a-zA-Z0-9_]*)["`\]]?', cleaned, flags=re.IGNORECASE)
                # Trích xuất các tên cột xuất hiện trong mệnh đề WHERE để ưu tiên lấy mẫu distinct
                where_part = ""
                m_where = re.search(r"\bWHERE\b(.*)$", cleaned, flags=re.IGNORECASE | re.DOTALL)
                if m_where:
                    where_part = m_where.group(1)
                where_idents = set(re.findall(r"\b([a-zA-Z_][a-zA-Z0-9_]*)\b", where_part.lower()))

                key_col_hints = (
                    "ngay", "thang", "date", "kho", "loai", "du_an", "project",
                    "trang_thai", "tinh_trang", "nhom", "ho_ten", "ho_va_ten",
                    "nhan_vien", "ten_vt", "ma_vt", "ncc", "supplier", "dvt",
                    "vi_tri", "chuc_danh", "sheet", "ca", "batch", "sloc",
                )

                diag: list[dict[str, Any]] = []
                for tn in list(dict.fromkeys(tbl_matches))[:2]:
                    try:
                        total_r = conn.execute(f'SELECT COUNT(*) FROM "{tn}"').fetchone()[0]
                        tinfo = conn.execute(f'PRAGMA table_info("{tn}")').fetchall()
                        col_metas = [
                            {"name": r[1], "type": str(r[2] or "").upper()}
                            for r in tinfo
                            if r[1] not in ("_row_id", "_search_norm")
                        ]
                        first_r = [
                            {k: v for k, v in dict(r).items() if k not in ("_row_id", "_search_norm") and v not in (None, "")}
                            for r in conn.execute(f'SELECT * FROM "{tn}" LIMIT 2').fetchall()
                        ]
                        try:
                            last_r = [
                                {k: v for k, v in dict(r).items() if k not in ("_row_id", "_search_norm") and v not in (None, "")}
                                for r in conn.execute(f'SELECT * FROM "{tn}" ORDER BY rowid DESC LIMIT 2').fetchall()
                            ]
                        except sqlite3.OperationalError:
                            # SQLite VIEW không có rowid -> lấy 2 dòng cuối bằng OFFSET
                            offset_val = max(0, int(total_r) - 2)
                            last_r = [
                                {k: v for k, v in dict(r).items() if k not in ("_row_id", "_search_norm") and v not in (None, "")}
                                for r in conn.execute(f'SELECT * FROM "{tn}" LIMIT 2 OFFSET ?', (offset_val,)).fetchall()
                            ]

                        # Chọn tối đa 6 cột text/date quan trọng (ưu tiên cột có mặt trong WHERE) để lấy tối đa 8 giá trị DISTINCT mẫu
                        scored_cols: list[tuple[int, str]] = []
                        for cm in col_metas:
                            cname = cm["name"]
                            ctype = cm["type"]
                            clow = cname.lower()
                            if ctype in ("INTEGER", "REAL", "NUMERIC", "FLOAT") and clow not in where_idents:
                                continue
                            prio = 0
                            if clow in where_idents:
                                prio += 100
                            if any(h in clow for h in key_col_hints):
                                prio += 30
                            if ctype in ("TEXT", ""):
                                prio += 10
                            if prio > 0:
                                scored_cols.append((prio, cname))
                        scored_cols.sort(key=lambda x: x[0], reverse=True)

                        distinct_samples: dict[str, list[str]] = {}
                        for _prio, cname in scored_cols[:6]:
                            try:
                                is_date_col = any(k in cname.lower() for k in ("ngay", "date", "thang"))
                                if is_date_col and total_r <= 25000:
                                    d_rows = conn.execute(
                                        f'SELECT DISTINCT CAST("{cname}" AS TEXT) AS v FROM "{tn}" '
                                        f'WHERE "{cname}" IS NOT NULL AND TRIM(CAST("{cname}" AS TEXT)) != \'\' '
                                        f'ORDER BY v DESC LIMIT 8'
                                    ).fetchall()
                                else:
                                    d_rows = conn.execute(
                                        f'SELECT DISTINCT CAST("{cname}" AS TEXT) AS v FROM "{tn}" '
                                        f'WHERE "{cname}" IS NOT NULL AND TRIM(CAST("{cname}" AS TEXT)) != \'\' '
                                        f'LIMIT 8'
                                    ).fetchall()
                                vals = []
                                for dr in d_rows:
                                    s_val = re.sub(r"\s+", " ", str(dr[0])).strip()
                                    if s_val:
                                        vals.append(s_val[:60] + ("..." if len(s_val) > 60 else ""))
                                if vals:
                                    distinct_samples[cname] = vals
                            except Exception:
                                continue

                        diag.append({
                            "table": tn,
                            "total_rows": total_r,
                            "columns": [c["name"] for c in col_metas[:30]],
                            "first_rows": first_r,
                            "last_rows": last_r,
                            "distinct_samples": distinct_samples,
                        })
                    except Exception:
                        pass
                if diag:
                    res_out["zero_row_diagnostics"] = diag
            return res_out
        except Exception as exc:
            return {
                "sql": cleaned,
                "error": str(exc),
                "hint": "Hãy kiểm tra lại tên bảng và tên cột trong sơ đồ SQLite. Luôn dùng vn_norm(cot) để so sánh tiếng Việt không dấu và dùng LIKE 'YYYY-MM-DD%' cho cột ngày.",
            }
        finally:
            conn.close()

    def query_overtime(
        self,
        date_iso: str = "",
        staff_keyword: str = "",
        month: int | None = None,
        year: int | None = None,
        limit: int = 80,
    ) -> dict[str, Any]:
        """Tra cứu nhanh & chính xác lịch sử tăng ca (song song 2 cột Giờ ĐK & Giờ Thực tế vân tay) ưu tiên từ view v_tang_ca."""
        staff_norm = strip_accents(staff_keyword).strip() if staff_keyword else ""
        conn = self._connect(readonly=True)
        sources_matched: list[dict[str, Any]] = []
        total_records = 0
        try:
            has_v_tang_ca = conn.execute(
                "SELECT 1 FROM sqlite_master WHERE type='view' AND name='v_tang_ca'"
            ).fetchone()
            if has_v_tang_ca:
                where_parts: list[str] = []
                params: list[Any] = []
                if date_iso:
                    where_parts.append("ngay = ?")
                    params.append(date_iso.strip()[:10])
                elif month:
                    yy = year or dt.date.today().year
                    where_parts.append("ngay LIKE ?")
                    params.append(f"{yy:04d}-{int(month):02d}-%")
                if staff_norm:
                    toks = [tk for tk in staff_norm.split() if tk]
                    for tk in toks:
                        where_parts.append("(vn_norm(ho_ten) LIKE ? OR ma_nv LIKE ? OR _search_norm LIKE ?)")
                        params.extend([f"%{tk}%", f"%{tk}%", f"%{tk}%"])
                where_sql = f"WHERE {' AND '.join(where_parts)}" if where_parts else ""
                sql = f"""
                    SELECT ngay, ma_nv, ho_ten, bo_phan, vi_tri, nhom_cham_cong,
                        so_phieu, khung_tc_dk, ly_do, check_in, check_out, cac_luot_quet,
                        gio_tc_dk, gio_tc_thuc_te, chenh_lech_tc,
                        trang_thai_tang_ca, trang_thai_cham_cong, nguon_du_lieu
                    FROM v_tang_ca
                    {where_sql}
                    ORDER BY ngay ASC, ma_nv ASC
                    LIMIT ?
                """
                rows = [dict(r) for r in conn.execute(sql, params + [max(limit, 120)]).fetchall()]
                tong_dk = round(sum(float(r.get("gio_tc_dk") or 0.0) for r in rows), 2)
                tong_tt = round(sum(float(r.get("gio_tc_thuc_te") or 0.0) for r in rows), 2)
                return {
                    "date_iso": date_iso,
                    "month": month,
                    "year": year,
                    "staff_keyword": staff_keyword,
                    "total_records": len(rows),
                    "tong_gio_tc_dk": tong_dk,
                    "tong_gio_tc_thuc_te": tong_tt,
                    "sources": [
                        {
                            "table": "v_tang_ca",
                            "sheet": "Tổng hợp Tăng ca (Song song Giờ ĐK & Giờ Thực tế vân tay)",
                            "matched_count": len(rows),
                            "rows": rows,
                        }
                    ] if rows else [],
                }

            catalog = self.get_catalog()
            # Fallback cho bản cũ chưa có view v_tang_ca
            ot_tables = [
                t for t in catalog
                if any(k in t["table_name"] for k in ("tang_ca", "tangca", "overtime"))
                and not t["table_name"].endswith(("van_tay", "data_kho", "phieu_dktc", "nhan_su_kho"))
            ]
            ot_tables.sort(
                key=lambda t: (
                    0 if "nhap_lieu" in t["table_name"] else (1 if "lich_su" in t["table_name"] else 2),
                    t["table_name"],
                )
            )

            date_patterns: list[str] = []
            matrix_date_col = ""
            if date_iso:
                m = re.match(r"^(\d{4})-(\d{2})-(\d{2})$", date_iso.strip())
                if m:
                    yy, mm, dd = int(m.group(1)), int(m.group(2)), int(m.group(3))
                    date_patterns = [
                        f"{yy:04d}-{mm:02d}-{dd:02d}%",
                        f"{dd:02d}/{mm:02d}/{yy:04d}%",
                        f"{dd}/{mm}/{yy:04d}%",
                        f"{dd:02d}/{mm:02d}",
                    ]
                    matrix_date_col = f"ngay_{yy:04d}_{mm:02d}_{dd:02d}"
            elif month:
                yy = year or dt.date.today().year
                date_patterns = [
                    f"{yy:04d}-{month:02d}-%",
                    f"%/{month:02d}/{yy:04d}%",
                    f"%/{month}/{yy:04d}%",
                ]
            for t in ot_tables:
                tname = t["table_name"]
                col_names = [c["name"] for c in t["columns"]]
                # Dạng 1: Bảng dòng chi tiết (có cột ngày như ngay_thang, ngay)
                date_col = next((c for c in col_names if c in ("ngay_thang", "ngay", "ngay_tang_ca", "date")), "")
                if date_col:
                    where_parts: list[str] = []
                    params: list[Any] = []
                    # Bỏ các dòng trống không có tên nhân viên
                    name_col = next((c for c in col_names if any(k in c for k in ("ho_va_ten", "ho_ten", "ten_nhan_vien", "ten"))), "")
                    if name_col:
                        where_parts.append(f'"{name_col}" IS NOT NULL AND TRIM(CAST("{name_col}" AS TEXT)) != ""')
                    if date_patterns:
                        dp_sql = " OR ".join(f'CAST("{date_col}" AS TEXT) LIKE ?' for _ in date_patterns)
                        where_parts.append(f"({dp_sql})")
                        params.extend(date_patterns)
                    if staff_norm:
                        where_parts.append('"_search_norm" LIKE ?')
                        params.append(f"%{staff_norm}%")
                    where_sql = f"WHERE {' AND '.join(where_parts)}" if where_parts else ""
                    sql = f'SELECT * FROM "{tname}" {where_sql} ORDER BY _row_id DESC LIMIT ?'
                    params.append(limit)
                    rows = [
                        {k: v for k, v in dict(r).items() if k not in ("_row_id", "_search_norm") and v not in (None, "")}
                        for r in conn.execute(sql, params).fetchall()
                    ]
                    if rows:
                        total_records += len(rows)
                        sources_matched.append({
                            "table": tname,
                            "sheet": t["sheet_name"],
                            "matched_count": len(rows),
                            "rows": rows,
                        })
                # Dạng 2: Bảng ma trận chấm công LAN / bảng công (chỉ lấy cột tăng ca `_tc` hoặc cột ngày của bảng `tang_ca`, KHÔNG lấy cột `_hc` hành chính)
                elif matrix_date_col:
                    mcol = next(
                        (
                            c for c in col_names
                            if c == f"{matrix_date_col}_tc"
                            or (c == matrix_date_col and "bang_cong" not in tname)
                        ),
                        "",
                    )
                    if not mcol:
                        continue
                    name_col = next((c for c in col_names if "ho_ten" in c or "ten" in c), "")
                    msnv_col = next((c for c in col_names if "ma_so" in c or "msnv" in c), "")
                    sel_cols = [c for c in (msnv_col, name_col, "chuc_danh_in_hoa", mcol, "tong_tang_ca") if c and c in col_names]
                    sel_sql = ", ".join(f'"{c}"' for c in sel_cols)
                    where_parts = [f'"{mcol}" IS NOT NULL AND CAST("{mcol}" AS REAL) > 0']
                    params = []
                    if staff_norm:
                        where_parts.append('"_search_norm" LIKE ?')
                        params.append(f"%{staff_norm}%")
                    rows = [
                        dict(r)
                        for r in conn.execute(
                            f'SELECT {sel_sql} FROM "{tname}" WHERE {" AND ".join(where_parts)} LIMIT ?',
                            params + [limit],
                        ).fetchall()
                    ]
                    if rows:
                        total_records += len(rows)
                        sources_matched.append({
                            "table": tname,
                            "sheet": t["sheet_name"],
                            "matched_count": len(rows),
                            "rows": rows,
                        })
                # Dạng 3: Truy vấn tăng ca theo THÁNG trên bảng ma trận Văn phòng LAN (VD: lan_vp_t12_tang_ca)
                elif month and "bang_cong" not in tname:
                    yy_m = year or dt.date.today().year
                    month_col_prefix = f"ngay_{yy_m:04d}_{month:02d}_"
                    m_tbl_mo = re.search(r"_t(\d{1,2})_", tname)
                    if m_tbl_mo:
                        matches_month_tbl = int(m_tbl_mo.group(1)) == month
                    else:
                        matches_month_tbl = any(c.startswith(month_col_prefix) for c in col_names)
                    if not matches_month_tbl:
                        continue
                    name_col = next((c for c in col_names if "ho_ten" in c or "ten" in c), "")
                    msnv_col = next((c for c in col_names if "ma_so" in c or "msnv" in c), "")
                    sel_cols = [
                        c for c in (msnv_col, name_col, "chuc_danh_in_hoa", "tc_ngay_thuong", "cn_le", "tong_tang_ca")
                        if c and c in col_names
                    ]
                    if not sel_cols:
                        continue
                    sel_sql = ", ".join(f'"{c}"' for c in sel_cols)
                    where_parts = []
                    params = []
                    if name_col:
                        where_parts.append(f'"{name_col}" IS NOT NULL AND TRIM(CAST("{name_col}" AS TEXT)) != ""')
                    if staff_norm:
                        where_parts.append('"_search_norm" LIKE ?')
                        params.append(f"%{staff_norm}%")
                    elif "tong_tang_ca" in col_names:
                        where_parts.append('CAST("tong_tang_ca" AS REAL) > 0')
                    where_sql = f"WHERE {' AND '.join(where_parts)}" if where_parts else ""
                    rows = [
                        dict(r)
                        for r in conn.execute(
                            f'SELECT {sel_sql} FROM "{tname}" {where_sql} LIMIT ?',
                            params + [limit],
                        ).fetchall()
                    ]
                    # Nếu tháng đó khối VP chưa có ai > 0 giờ, vẫn trả về danh sách tổng hợp VP để báo cáo đầy đủ
                    if not rows and not staff_norm and name_col:
                        rows = [
                            dict(r)
                            for r in conn.execute(
                                f'SELECT {sel_sql} FROM "{tname}" WHERE "{name_col}" IS NOT NULL AND TRIM(CAST("{name_col}" AS TEXT)) != "" LIMIT ?',
                                [limit],
                            ).fetchall()
                        ]
                    if rows:
                        total_records += len(rows)
                        sources_matched.append({
                            "table": tname,
                            "sheet": t["sheet_name"],
                            "matched_count": len(rows),
                            "rows": rows,
                        })
            return {
                "date_iso": date_iso,
                "staff_keyword": staff_keyword,
                "month": month,
                "year": year,
                "total_records": total_records,
                "sources": sources_matched,
            }
        finally:
            conn.close()

    def query_gas_debt(
        self,
        gas_keyword: str = "",
        month: int | None = None,
        year: int | None = None,
    ) -> dict[str, Any]:
        """Tra cứu tức thì công nợ vỏ khí (Nhập, Xuất, Công nợ theo tháng/năm và Tổng lũy kế) từ View v_cong_no_vo_khi."""
        conn = self._connect(readonly=True)
        try:
            has_view = conn.execute(
                "SELECT 1 FROM sqlite_master WHERE type='view' AND name='v_cong_no_vo_khi'"
            ).fetchone()
            if not has_view:
                return {"error": "Chưa có dữ liệu bảng Công nợ vỏ khí (v_cong_no_vo_khi).", "rows": []}

            where_parts: list[str] = []
            params: list[Any] = []
            if gas_keyword.strip():
                g_norm = re.sub(r"\bc02\b", "co2", strip_accents(gas_keyword).strip())
                # Chuẩn hóa CO2 / C02 (kể cả trong cụm như 'C02 PN' -> 'CO2 PN')
                if g_norm == "co2":
                    where_parts.append("(vn_norm(loai_khi) LIKE '%co2%' OR vn_norm(loai_khi) LIKE '%c02%')")
                else:
                    where_parts.append("vn_norm(loai_khi) LIKE ?")
                    params.append(f"%{g_norm}%")

            if month and year:
                where_parts.append("(vn_norm(thang_nam) LIKE ? OR vn_norm(thang_nam) = 'tong')")
                params.append(f"%thang {month} - nam {year}%")
            elif month:
                where_parts.append("(vn_norm(thang_nam) LIKE ? OR vn_norm(thang_nam) = 'tong')")
                params.append(f"%thang {month} %")
            elif year:
                where_parts.append("(vn_norm(thang_nam) LIKE ? OR vn_norm(thang_nam) = 'tong')")
                params.append(f"%nam {year}%")

            where_sql = f"WHERE {' AND '.join(where_parts)}" if where_parts else ""
            rows = [
                dict(r)
                for r in conn.execute(
                    f"SELECT thang_nam, loai_khi, nhap, xuat, cong_no FROM v_cong_no_vo_khi {where_sql} LIMIT 120",
                    params,
                ).fetchall()
            ]
            # Lấy thêm phạm vi tháng/năm đang có trong bảng
            months_avail = [
                r[0] for r in conn.execute("SELECT DISTINCT thang_nam FROM v_cong_no_vo_khi").fetchall()
            ]
            return {
                "gas_keyword": gas_keyword,
                "month": month,
                "year": year,
                "matched_count": len(rows),
                "available_periods_count": len(months_avail),
                "latest_period": months_avail[-1] if months_avail else "",
                "rows": rows,
            }
        finally:
            conn.close()

    # -------------------- TRUY XUẤT NGUỒN GỐC LÔ HÀNG (MATERIAL TIMELINE v3.0.0) --------------------

    @staticmethod
    def _classify_timeline_event(loai_gd: str, movement_type: str, so_luong: float) -> str:
        mvt = re.sub(r"\.0$", "", str(movement_type or "").strip())
        lgd = strip_accents(str(loai_gd or "")).strip().lower()
        if (
            mvt in {"309", "311", "312", "313", "315", "321", "322", "343", "344", "411", "412", "413"}
            or "chuyen" in lgd
            or "transfer" in lgd
        ):
            return "transfer"
        if (
            mvt in {"101", "105", "501", "531", "561", "671"}
            or ("nhap" in lgd and "xuat" not in lgd)
            or (not mvt and so_luong > 0 and "xuat" not in lgd)
        ):
            return "in"
        if (
            mvt in {"102", "122", "201", "202", "221", "261", "262", "551", "601", "641", "643"}
            or "xuat" in lgd
            or so_luong < 0
        ):
            return "out"
        return "in" if so_luong >= 0 else "out"

    def _build_timeline_filter(
        self,
        q_raw: str,
        b_raw: str,
        p_raw: str,
        exact_q: bool = True,
    ) -> tuple[str, list[Any]]:
        parts: list[str] = []
        params: list[Any] = []
        if q_raw:
            is_code = bool(re.fullmatch(r"\d{7,10}", q_raw))
            is_compact = (" " not in q_raw) and (len(q_raw) >= 3)
            if is_code:
                parts.append("TRIM(ma_vt) = ?")
                params.append(q_raw)
            elif is_compact and exact_q:
                parts.append("(UPPER(TRIM(ma_vt)) = UPPER(?) OR UPPER(TRIM(batch)) = UPPER(?))")
                params.extend([q_raw, q_raw])
            else:
                toks = [t for t in strip_accents(q_raw).split() if len(t) >= 2]
                if toks:
                    tok_conds = []
                    for tk in toks[:6]:
                        tok_conds.append("(_search_norm LIKE ? OR UPPER(TRIM(batch)) LIKE UPPER(?) OR TRIM(ma_vt) LIKE ?)")
                        params.extend([f"%{tk}%", f"%{tk}%", f"%{tk}%"])
                    parts.append("(" + " AND ".join(tok_conds) + ")")
                else:
                    parts.append("(_search_norm LIKE ? OR UPPER(TRIM(batch)) LIKE UPPER(?))")
                    params.extend([f"%{strip_accents(q_raw)}%", f"%{q_raw}%"])

        if b_raw:
            if exact_q:
                parts.append("UPPER(TRIM(batch)) = UPPER(?)")
                params.append(b_raw)
            else:
                parts.append("UPPER(TRIM(batch)) LIKE UPPER(?)")
                params.append(f"%{b_raw}%")

        if p_raw:
            p_toks = [t for t in strip_accents(p_raw).split() if len(t) >= 2]
            if p_toks:
                for pt in p_toks[:5]:
                    parts.append("vn_norm(du_an) LIKE ?")
                    params.append(f"%{pt}%")
            else:
                parts.append("vn_norm(du_an) LIKE ?")
                params.append(f"%{strip_accents(p_raw)}%")

        return (" AND ".join(parts) if parts else "1=1"), params

    def get_material_timeline(
        self,
        query: str = "",
        batch: str = "",
        project: str = "",
        limit: int = 200,
    ) -> dict[str, Any]:
        """Truy xuất nguồn gốc lô hàng: Tồn hiện tại ZMM07 + Toàn bộ dòng thời gian Nhập/Xuất/Chuyển MB51 + Kế hoạch giao hàng."""
        q_raw = str(query or "").strip()
        b_raw = str(batch or "").strip()
        p_raw = str(project or "").strip()
        lim = max(1, min(int(limit or 200), 1000))

        empty_summary = {
            "query": q_raw,
            "batch_filter": b_raw,
            "project_filter": p_raw,
            "ma_vt_list": [],
            "ten_vt": "",
            "batches": [],
            "projects": [],
            "kho_list": [],
            "dvt": "",
            "tong_nhap": 0.0,
            "tong_xuat": 0.0,
            "ton_uu": 0.0,
            "ton_blocked": 0.0,
            "tong_ton_hien_tai": 0.0,
            "so_su_kien": 0,
            "ngay_dau_tien": "",
            "ngay_gan_nhat": "",
        }
        if not q_raw and not b_raw and not p_raw:
            return {
                "ok": True,
                "found": False,
                "summary": empty_summary,
                "current_stock": [],
                "events": [],
                "upcoming_deliveries": [],
            }

        conn = self._connect(readonly=True)
        try:
            views = {
                r[0]
                for r in conn.execute("SELECT name FROM sqlite_master WHERE type='view'").fetchall()
            }

            # 1. Tồn kho hiện tại (chỉ lấy ZMM07 chuẩn từ v_ton_kho)
            stock_rows: list[dict[str, Any]] = []
            if "v_ton_kho" in views:
                w_sql, w_params = self._build_timeline_filter(q_raw, b_raw, p_raw, exact_q=True)
                sql_tk = (
                    "SELECT kho, sheet, loai_ton, ma_vt, ten_vt, nhom_vt, batch, "
                    "ton_kha_dung, ton_blocked, tong_ton, dvt, du_an, vi_tri, sloc, mang_thep "
                    f"FROM v_ton_kho WHERE LOWER(TRIM(sheet)) = 'zmm07' AND ({w_sql}) "
                    "ORDER BY tong_ton DESC, du_an ASC, batch ASC LIMIT 200"
                )
                stock_rows = [dict(r) for r in conn.execute(sql_tk, w_params).fetchall()]
                if not stock_rows:
                    w_sql2, w_params2 = self._build_timeline_filter(q_raw, b_raw, p_raw, exact_q=False)
                    sql_tk2 = (
                        "SELECT kho, sheet, loai_ton, ma_vt, ten_vt, nhom_vt, batch, "
                        "ton_kha_dung, ton_blocked, tong_ton, dvt, du_an, vi_tri, sloc, mang_thep "
                        f"FROM v_ton_kho WHERE LOWER(TRIM(sheet)) = 'zmm07' AND ({w_sql2}) "
                        "ORDER BY tong_ton DESC, du_an ASC, batch ASC LIMIT 200"
                    )
                    stock_rows = [dict(r) for r in conn.execute(sql_tk2, w_params2).fetchall()]

            # 2. Lịch sử giao dịch từ v_giao_dich (ưu tiên is_main = 1, sắp xếp thời gian tăng dần)
            gd_all_rows: list[dict[str, Any]] = []
            if "v_giao_dich" in views:
                w_sql, w_params = self._build_timeline_filter(q_raw, b_raw, p_raw, exact_q=True)
                sql_gd = (
                    "SELECT kho, sheet, is_main, ngay, ma_vt, ten_vt, nhom_vt, batch, "
                    "so_luong, loai_gd, dvt, du_an, dien_giai, so_phieu, so_po, "
                    "movement_type, sloc, reason_for_movement, loai_cap_phat, mang_thep "
                    f"FROM v_giao_dich WHERE is_main = 1 AND ({w_sql}) "
                    "ORDER BY CASE WHEN ngay = '' OR ngay IS NULL THEN '9999-99-99' ELSE ngay END ASC, ma_vt ASC, batch ASC"
                )
                gd_all_rows = [dict(r) for r in conn.execute(sql_gd, w_params).fetchall()]
                if not gd_all_rows:
                    w_sql2, w_params2 = self._build_timeline_filter(q_raw, b_raw, p_raw, exact_q=False)
                    sql_gd2 = (
                        "SELECT kho, sheet, is_main, ngay, ma_vt, ten_vt, nhom_vt, batch, "
                        "so_luong, loai_gd, dvt, du_an, dien_giai, so_phieu, so_po, "
                        "movement_type, sloc, reason_for_movement, loai_cap_phat, mang_thep "
                        f"FROM v_giao_dich WHERE is_main = 1 AND ({w_sql2}) "
                        "ORDER BY CASE WHEN ngay = '' OR ngay IS NULL THEN '9999-99-99' ELSE ngay END ASC, ma_vt ASC, batch ASC"
                    )
                    gd_all_rows = [dict(r) for r in conn.execute(sql_gd2, w_params2).fetchall()]
                # Fallback không lọc is_main nếu vật tư chỉ có ở sheet phụ
                if not gd_all_rows:
                    w_sql3, w_params3 = self._build_timeline_filter(q_raw, b_raw, p_raw, exact_q=False)
                    sql_gd3 = (
                        "SELECT kho, sheet, is_main, ngay, ma_vt, ten_vt, nhom_vt, batch, "
                        "so_luong, loai_gd, dvt, du_an, dien_giai, so_phieu, so_po, "
                        "movement_type, sloc, reason_for_movement, loai_cap_phat, mang_thep "
                        f"FROM v_giao_dich WHERE ({w_sql3}) "
                        "ORDER BY CASE WHEN ngay = '' OR ngay IS NULL THEN '9999-99-99' ELSE ngay END ASC, ma_vt ASC, batch ASC"
                    )
                    gd_all_rows = [dict(r) for r in conn.execute(sql_gd3, w_params3).fetchall()]

            tong_nhap = 0.0
            tong_xuat = 0.0
            events_all: list[dict[str, Any]] = []
            valid_dates: list[str] = []

            for r in gd_all_rows:
                qty_val = float(r.get("so_luong") or 0.0)
                mvt_clean = re.sub(r"\.0$", "", str(r.get("movement_type") or "").strip())
                ev_type = self._classify_timeline_event(
                    str(r.get("loai_gd") or ""),
                    mvt_clean,
                    qty_val,
                )
                if ev_type == "in":
                    tong_nhap += abs(qty_val)
                elif ev_type == "out":
                    tong_xuat += abs(qty_val)
                ngay_s = str(r.get("ngay") or "").strip()
                if re.match(r"^\d{4}-\d{2}-\d{2}", ngay_s):
                    valid_dates.append(ngay_s[:10])

                events_all.append(
                    {
                        "ngay": ngay_s,
                        "event_type": ev_type,
                        "loai_gd": str(r.get("loai_gd") or ""),
                        "movement_type": mvt_clean,
                        "so_luong": round(qty_val, 3),
                        "dvt": str(r.get("dvt") or ""),
                        "ma_vt": str(r.get("ma_vt") or ""),
                        "ten_vt": str(r.get("ten_vt") or ""),
                        "batch": str(r.get("batch") or ""),
                        "du_an": str(r.get("du_an") or ""),
                        "kho": str(r.get("kho") or ""),
                        "sheet": str(r.get("sheet") or ""),
                        "loai_cap_phat": str(r.get("loai_cap_phat") or ""),
                        "so_phieu": str(r.get("so_phieu") or ""),
                        "so_po": str(r.get("so_po") or ""),
                        "ghi_chu": str(r.get("dien_giai") or ""),
                        "sloc": str(r.get("sloc") or ""),
                    }
                )

            # Tổng hợp metadata & KPIs
            ma_vt_set: list[str] = []
            batches_set: list[str] = []
            projects_set: list[str] = []
            kho_set: list[str] = []
            ten_vt = ""
            dvt = ""

            for row in stock_rows + events_all:
                mv = str(row.get("ma_vt") or "").strip()
                if mv and mv not in ma_vt_set:
                    ma_vt_set.append(mv)
                if not ten_vt and str(row.get("ten_vt") or "").strip():
                    ten_vt = str(row["ten_vt"]).strip()
                if not dvt and str(row.get("dvt") or "").strip():
                    dvt = str(row["dvt"]).strip()
                bt = str(row.get("batch") or "").strip()
                if bt and bt not in batches_set:
                    batches_set.append(bt)
                pj = str(row.get("du_an") or "").strip()
                if pj and pj not in projects_set:
                    projects_set.append(pj)
                kh = str(row.get("kho") or "").strip()
                if kh and kh not in kho_set:
                    kho_set.append(kh)

            ton_uu = sum(float(r.get("ton_kha_dung") or 0.0) for r in stock_rows)
            ton_blocked = sum(float(r.get("ton_blocked") or 0.0) for r in stock_rows)
            tong_ton_hien_tai = sum(float(r.get("tong_ton") or 0.0) for r in stock_rows)

            # 3. Kế hoạch giao hàng liên quan từ v_ke_hoach_giao_hang
            upcoming_rows: list[dict[str, Any]] = []
            if "v_ke_hoach_giao_hang" in views:
                if ma_vt_set:
                    ph = ",".join("?" for _ in ma_vt_set[:20])
                    kh_sql = (
                        "SELECT kho, sheet, ngay_du_kien, so_ib, ncc, ma_vt, ten_vt, "
                        "so_luong, sl_con_lai, dvt, batch, du_an, so_po, trang_thai, ngay_thuc_giao, ghi_chu "
                        f"FROM v_ke_hoach_giao_hang WHERE TRIM(ma_vt) IN ({ph}) "
                        "ORDER BY ngay_du_kien DESC LIMIT 50"
                    )
                    upcoming_rows = [dict(r) for r in conn.execute(kh_sql, ma_vt_set[:20]).fetchall()]
                elif p_raw:
                    kh_sql = (
                        "SELECT kho, sheet, ngay_du_kien, so_ib, ncc, ma_vt, ten_vt, "
                        "so_luong, sl_con_lai, dvt, batch, du_an, so_po, trang_thai, ngay_thuc_giao, ghi_chu "
                        "FROM v_ke_hoach_giao_hang WHERE vn_norm(du_an) LIKE ? "
                        "ORDER BY ngay_du_kien DESC LIMIT 50"
                    )
                    upcoming_rows = [dict(r) for r in conn.execute(kh_sql, [f"%{strip_accents(p_raw)}%"]).fetchall()]

            found = bool(stock_rows or events_all or upcoming_rows)
            summary = {
                "query": q_raw,
                "batch_filter": b_raw,
                "project_filter": p_raw,
                "ma_vt_list": ma_vt_set,
                "ten_vt": ten_vt,
                "batches": batches_set,
                "projects": projects_set,
                "kho_list": kho_set,
                "dvt": dvt,
                "tong_nhap": round(tong_nhap, 3),
                "tong_xuat": round(tong_xuat, 3),
                "ton_uu": round(ton_uu, 3),
                "ton_blocked": round(ton_blocked, 3),
                "tong_ton_hien_tai": round(tong_ton_hien_tai, 3),
                "so_su_kien": len(events_all),
                "ngay_dau_tien": min(valid_dates) if valid_dates else "",
                "ngay_gan_nhat": max(valid_dates) if valid_dates else "",
            }
            return {
                "ok": True,
                "found": found,
                "summary": summary,
                "current_stock": stock_rows,
                "events": events_all[:lim],
                "events_truncated": len(events_all) > lim,
                "upcoming_deliveries": upcoming_rows,
            }
        finally:
            conn.close()

    def suggest_material_timeline(self, query: str = "", limit: int = 12) -> list[dict[str, Any]]:
        """Gợi ý nhanh (autocomplete) Mã VT / Số Lô / Tên vật tư từ v_ton_kho (ZMM07) & v_giao_dich."""
        q_raw = str(query or "").strip()
        lim = max(1, min(int(limit or 12), 50))
        conn = self._connect(readonly=True)
        try:
            views = {
                r[0]
                for r in conn.execute("SELECT name FROM sqlite_master WHERE type='view'").fetchall()
            }
            results: list[dict[str, Any]] = []
            seen: set[tuple[str, str, str]] = set()

            if "v_ton_kho" in views:
                if not q_raw:
                    rows = conn.execute(
                        "SELECT ma_vt, ten_vt, batch, du_an, ton_kha_dung, ton_blocked, tong_ton, dvt, kho "
                        "FROM v_ton_kho WHERE LOWER(TRIM(sheet)) = 'zmm07' AND tong_ton > 0 "
                        "ORDER BY tong_ton DESC LIMIT ?",
                        [lim * 2],
                    ).fetchall()
                else:
                    q_norm = strip_accents(q_raw).strip()
                    toks = [t for t in q_norm.split() if len(t) >= 2]
                    if len(toks) > 1:
                        conds = " AND ".join(
                            "(_search_norm LIKE ? OR UPPER(TRIM(batch)) LIKE UPPER(?) OR TRIM(ma_vt) LIKE ?)"
                            for _ in toks[:5]
                        )
                        params: list[Any] = []
                        for tk in toks[:5]:
                            params.extend([f"%{tk}%", f"%{tk}%", f"%{tk}%"])
                        params.append(lim * 3)
                        rows = conn.execute(
                            f"SELECT ma_vt, ten_vt, batch, du_an, ton_kha_dung, ton_blocked, tong_ton, dvt, kho "
                            f"FROM v_ton_kho WHERE LOWER(TRIM(sheet)) = 'zmm07' AND ({conds}) "
                            "ORDER BY tong_ton DESC LIMIT ?",
                            params,
                        ).fetchall()
                    else:
                        rows = conn.execute(
                            "SELECT ma_vt, ten_vt, batch, du_an, ton_kha_dung, ton_blocked, tong_ton, dvt, kho "
                            "FROM v_ton_kho WHERE LOWER(TRIM(sheet)) = 'zmm07' "
                            "AND (TRIM(ma_vt) LIKE ? OR UPPER(TRIM(batch)) LIKE UPPER(?) OR _search_norm LIKE ?) "
                            "ORDER BY CASE WHEN TRIM(ma_vt) = ? OR UPPER(TRIM(batch)) = UPPER(?) THEN 0 "
                            "WHEN TRIM(ma_vt) LIKE ? OR UPPER(TRIM(batch)) LIKE UPPER(?) THEN 1 ELSE 2 END, "
                            "tong_ton DESC LIMIT ?",
                            [
                                f"%{q_raw}%", f"%{q_raw}%", f"%{q_norm}%",
                                q_raw, q_raw,
                                f"{q_raw}%", f"{q_raw}%",
                                lim * 3,
                            ],
                        ).fetchall()

                for r in rows:
                    key = (str(r["ma_vt"] or "").strip(), str(r["batch"] or "").strip(), str(r["du_an"] or "").strip())
                    if key in seen:
                        continue
                    seen.add(key)
                    results.append(
                        {
                            "ma_vt": key[0],
                            "ten_vt": str(r["ten_vt"] or "").strip(),
                            "batch": key[1],
                            "du_an": key[2],
                            "ton_kha_dung": round(float(r["ton_kha_dung"] or 0.0), 3),
                            "ton_blocked": round(float(r["ton_blocked"] or 0.0), 3),
                            "tong_ton": round(float(r["tong_ton"] or 0.0), 3),
                            "dvt": str(r["dvt"] or "").strip(),
                            "kho": str(r["kho"] or "").strip(),
                            "source": "ZMM07",
                        }
                    )
                    if len(results) >= lim:
                        return results

            # Bổ sung từ v_giao_dich (các mã/lô đã xuất hết tồn = 0 nhưng vẫn có lịch sử giao dịch)
            if len(results) < lim and q_raw and "v_giao_dich" in views:
                q_norm = strip_accents(q_raw).strip()
                gd_rows = conn.execute(
                    "SELECT ma_vt, ten_vt, batch, du_an, dvt, kho "
                    "FROM v_giao_dich WHERE is_main = 1 "
                    "AND (TRIM(ma_vt) LIKE ? OR UPPER(TRIM(batch)) LIKE UPPER(?) OR _search_norm LIKE ?) "
                    "GROUP BY ma_vt, batch, du_an "
                    "ORDER BY MAX(ngay) DESC LIMIT ?",
                    [f"%{q_raw}%", f"%{q_raw}%", f"%{q_norm}%", (lim - len(results)) * 3],
                ).fetchall()
                for r in gd_rows:
                    key = (str(r["ma_vt"] or "").strip(), str(r["batch"] or "").strip(), str(r["du_an"] or "").strip())
                    if key in seen:
                        continue
                    seen.add(key)
                    results.append(
                        {
                            "ma_vt": key[0],
                            "ten_vt": str(r["ten_vt"] or "").strip(),
                            "batch": key[1],
                            "du_an": key[2],
                            "ton_kha_dung": 0.0,
                            "ton_blocked": 0.0,
                            "tong_ton": 0.0,
                            "dvt": str(r["dvt"] or "").strip(),
                            "kho": str(r["kho"] or "").strip(),
                            "source": "MB51",
                        }
                    )
                    if len(results) >= lim:
                        break
            return results
        finally:
            conn.close()
