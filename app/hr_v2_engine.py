from __future__ import annotations

import csv
import datetime as dt
import io
import json
import re
import shutil
import sqlite3
import tempfile
import unicodedata
from pathlib import Path
from typing import Any

import httpx
from openpyxl import load_workbook

from app.config import DATA_DIR, GSHEETS_DIR, ensure_directories
from app.text_utils import strip_accents

TANG_CA_SHEET_ID = "1_VlDTuHgBzQhaIWAQJp5OodqHwpPUpSIUtZu4K41hzA"
TANG_CA_GID = "514599121"
TANG_CA_CSV_URL = (
    f"https://docs.google.com/spreadsheets/d/{TANG_CA_SHEET_ID}/export?format=csv&gid={TANG_CA_GID}"
)
TANG_CA_CACHE_CSV = GSHEETS_DIR / "gs_tangca_nhap_lieu.csv"

TRUC_TIEP_POSITIONS_NORM = {
    "tho phu kho",
    "to truong",
    "lai xe nang",
    "phu kho",
}

FORBIDDEN_PII_COLS_NORM = {"cccd", "cmnd", "cccd/cmnd", "bhxh", "so bhxh", "so cccd"}


def _nfc(s: str) -> str:
    return unicodedata.normalize("NFC", str(s or ""))


def _clean_ma_nv(val: Any) -> str:
    if val is None:
        return ""
    s = str(val).strip()
    if s.endswith(".0") and s[:-2].isdigit():
        s = s[:-2]
    if not s or s == "0":
        return ""
    return s


def _parse_time_to_min(val: Any) -> int | None:
    if val is None:
        return None
    if isinstance(val, dt.datetime):
        return val.hour * 60 + val.minute
    if isinstance(val, dt.time):
        return val.hour * 60 + val.minute
    s = str(val).strip()
    if not s:
        return None
    m = re.match(r"^(\d{1,2}):(\d{2})(?::\d{2})?$", s)
    if m:
        hh, mm = int(m.group(1)), int(m.group(2))
        if 0 <= hh <= 23 and 0 <= mm <= 59:
            return hh * 60 + mm
    return None


def _fmt_min(m: int | None) -> str:
    if m is None:
        return ""
    if m >= 24 * 60:
        m2 = m - 24 * 60
        return f"{m2 // 60:02d}:{m2 % 60:02d} (+1)"
    return f"{m // 60:02d}:{m % 60:02d}"


def _parse_single_date_iso(val: Any, prefer_dmy: bool = True, expected_month: int | None = None) -> str:
    """Chuẩn hóa ngày sang YYYY-MM-DD, hỗ trợ cả datetime Excel lẫn chuỗi DD/MM/YYYY hoặc MM/DD/YYYY."""
    if val is None:
        return ""
    if isinstance(val, dt.datetime):
        d = val.date()
        # Chống lỗi Excel US-locale đảo ngày/tháng (VD expected_month=12 nhưng đọc ra 2026-01-12..2026-12-12)
        if expected_month and d.month != expected_month and d.day == expected_month and 1 <= d.month <= 31:
            try:
                d = dt.date(d.year, expected_month, d.month)
            except ValueError:
                pass
        return d.strftime("%Y-%m-%d")
    if isinstance(val, dt.date):
        d = val
        if expected_month and d.month != expected_month and d.day == expected_month and 1 <= d.month <= 31:
            try:
                d = dt.date(d.year, expected_month, d.month)
            except ValueError:
                pass
        return d.strftime("%Y-%m-%d")

    s = str(val).strip()
    if not s:
        return ""
    m_iso = re.match(r"^(\d{4})-(\d{1,2})-(\d{1,2})", s)
    if m_iso:
        y, mo, da = int(m_iso.group(1)), int(m_iso.group(2)), int(m_iso.group(3))
        if expected_month and mo != expected_month and da == expected_month and 1 <= mo <= 31:
            mo, da = expected_month, mo
        try:
            return dt.date(y, mo, da).strftime("%Y-%m-%d")
        except ValueError:
            return s[:10]

    m_sl = re.match(r"^(\d{1,2})[/.-](\d{1,2})[/.-](\d{2,4})$", s)
    if m_sl:
        p1, p2, y = int(m_sl.group(1)), int(m_sl.group(2)), int(m_sl.group(3))
        if y < 100:
            y += 2000
        if p1 > 12 and 1 <= p2 <= 12:
            da, mo = p1, p2
        elif p2 > 12 and 1 <= p1 <= 12:
            mo, da = p1, p2
        elif expected_month:
            if p1 == expected_month and 1 <= p2 <= 31:
                mo, da = p1, p2
            elif p2 == expected_month and 1 <= p1 <= 31:
                da, mo = p1, p2
            else:
                da, mo = (p1, p2) if prefer_dmy else (p2, p1)
        else:
            da, mo = (p1, p2) if prefer_dmy else (p2, p1)
        try:
            return dt.date(y, mo, da).strftime("%Y-%m-%d")
        except ValueError:
            return s
    return s


def parse_mixed_date_column(raw_dates: list[str]) -> list[str]:
    """Chuẩn hóa cột ngày bị trộn lẫn MM/DD/YYYY (12/7/2026) và DD/MM/YYYY (18/12/2026) dựa trên ngữ cảnh dòng kế cận."""
    n = len(raw_dates)
    parsed: list[str] = [""] * n
    unambig_month: list[int | None] = [None] * n

    # Pass 1: xác định các dòng không mơ hồ (p1 > 12 hoặc p2 > 12 hoặc ISO)
    for i, raw in enumerate(raw_dates):
        s = str(raw or "").strip()
        if not s:
            continue
        m_iso = re.match(r"^(\d{4})-(\d{1,2})-(\d{1,2})", s)
        if m_iso:
            y, mo, da = int(m_iso.group(1)), int(m_iso.group(2)), int(m_iso.group(3))
            try:
                parsed[i] = dt.date(y, mo, da).strftime("%Y-%m-%d")
                unambig_month[i] = mo
            except ValueError:
                pass
            continue
        m_sl = re.match(r"^(\d{1,2})[/.-](\d{1,2})[/.-](\d{2,4})$", s)
        if m_sl:
            p1, p2, y = int(m_sl.group(1)), int(m_sl.group(2)), int(m_sl.group(3))
            if y < 100:
                y += 2000
            if p1 > 12 and 1 <= p2 <= 12:
                try:
                    parsed[i] = dt.date(y, p2, p1).strftime("%Y-%m-%d")
                    unambig_month[i] = p2
                except ValueError:
                    pass
            elif p2 > 12 and 1 <= p1 <= 12:
                try:
                    parsed[i] = dt.date(y, p1, p2).strftime("%Y-%m-%d")
                    unambig_month[i] = p1
                except ValueError:
                    pass

    # Pass 2: suy luận tháng ngữ cảnh từ các dòng gần nhất cho các ngày mơ hồ (p1 <= 12 và p2 <= 12)
    for i, raw in enumerate(raw_dates):
        if parsed[i]:
            continue
        s = str(raw or "").strip()
        if not s:
            continue
        m_sl = re.match(r"^(\d{1,2})[/.-](\d{1,2})[/.-](\d{2,4})$", s)
        if not m_sl:
            parsed[i] = s
            continue
        p1, p2, y = int(m_sl.group(1)), int(m_sl.group(2)), int(m_sl.group(3))
        if y < 100:
            y += 2000
        # Tìm tháng gần nhất trước hoặc sau dòng i
        ctx_mo: int | None = None
        for dist in range(1, 60):
            if i - dist >= 0 and unambig_month[i - dist]:
                ctx_mo = unambig_month[i - dist]
                break
            if i + dist < n and unambig_month[i + dist]:
                ctx_mo = unambig_month[i + dist]
                break
        if ctx_mo is not None:
            if p1 == ctx_mo and 1 <= p2 <= 31:
                mo, da = p1, p2
            elif p2 == ctx_mo and 1 <= p1 <= 31:
                da, mo = p1, p2
            else:
                # Ưu tiên chọn cái gần ctx_mo nhất (VD tháng 11 đứng trước tháng 12)
                if abs(p1 - ctx_mo) <= abs(p2 - ctx_mo):
                    mo, da = p1, p2
                else:
                    da, mo = p1, p2
        else:
            # Mặc định Google Sheets US locale (MM/DD/YYYY) nếu không có ngữ cảnh
            mo, da = p1, p2
        try:
            parsed[i] = dt.date(y, mo, da).strftime("%Y-%m-%d")
            unambig_month[i] = mo
        except ValueError:
            parsed[i] = s

    return parsed


def fetch_tang_ca_csv_rows(download: bool = True) -> list[dict[str, Any]]:
    """Tải trực tiếp CSV từ gid=514599121 (tab Nhập liệu thật của Bản sao TĂNG CA KHO) và parse ngày thông minh."""
    ensure_directories()
    csv_text = ""
    if download:
        try:
            with httpx.Client(timeout=20.0, follow_redirects=True) as client:
                resp = client.get(TANG_CA_CSV_URL)
                if resp.status_code == 200 and "SP" in resp.text[:200]:
                    csv_text = resp.text
                    TANG_CA_CACHE_CSV.write_text(csv_text, encoding="utf-8")
        except Exception:
            pass
    if not csv_text and TANG_CA_CACHE_CSV.exists():
        csv_text = TANG_CA_CACHE_CSV.read_text(encoding="utf-8", errors="ignore")
    if not csv_text:
        return []

    raw_rows = list(csv.reader(io.StringIO(csv_text)))
    if len(raw_rows) < 2:
        return []

    # Lọc các dòng dữ liệu thật (có Msnv hoặc Họ và tên)
    valid_raw: list[list[str]] = []
    for r in raw_rows[1:]:
        if len(r) < 4:
            continue
        msnv = _clean_ma_nv(r[2])
        ho_ten = str(r[3] or "").strip()
        if not msnv and not ho_ten:
            continue
        valid_raw.append(r)

    iso_dates = parse_mixed_date_column([r[1] if len(r) > 1 else "" for r in valid_raw])

    out: list[dict[str, Any]] = []
    for r, ngay_iso in zip(valid_raw, iso_dates):
        def _c(idx: int) -> str:
            return str(r[idx] or "").strip() if idx < len(r) else ""

        so_phieu = _c(0)
        ma_nv = _clean_ma_nv(_c(2))
        ho_ten = _c(3)
        ma_ct = _c(4)
        ten_ct = _c(5)
        tu_gio = _c(6) or _c(8)
        den_gio = _c(7) or _c(9)
        noi_dung = _c(10)
        raw_hours = _c(11).replace(",", ".")
        try:
            so_gio_dk = round(float(raw_hours), 2) if raw_hours else 0.0
        except ValueError:
            so_gio_dk = 0.0

        tu_min = _parse_time_to_min(tu_gio)
        den_min = _parse_time_to_min(den_gio)
        if so_gio_dk <= 0 and tu_min is not None and den_min is not None and den_min > tu_min:
            so_gio_dk = round((den_min - tu_min) / 60.0, 2)

        out.append(
            {
                "so_phieu": so_phieu,
                "ngay": ngay_iso,
                "ma_nv": ma_nv,
                "ho_ten": ho_ten,
                "ma_ct": ma_ct,
                "ten_ct": ten_ct,
                "tu_gio": _fmt_min(tu_min) or tu_gio,
                "den_gio": _fmt_min(den_min) or den_gio,
                "tu_min": tu_min,
                "den_min": den_min,
                "noi_dung": noi_dung,
                "so_gio_dk": so_gio_dk,
            }
        )
    return out


def _copy_to_temp(src: Path, td: Path) -> Path:
    dst = td / ("tmp" + src.suffix.lower())
    shutil.copy2(src, dst)
    return dst


def parse_qlns_workbook(fp: Path) -> list[dict[str, Any]]:
    """Đọc duy nhất sheet 'Danh Sách NV' từ Quản Lý Nhân Sự.xlsm/.xlsx, loại bỏ 100% CCCD & BHXH và 5,025 dòng 0 rác."""
    with tempfile.TemporaryDirectory() as td:
        tmp_fp = _copy_to_temp(fp, Path(td))
        wb = load_workbook(tmp_fp, read_only=True, data_only=True)
        try:
            target_sheet = next(
                (s for s in wb.sheetnames if strip_accents(s).strip() == "danh sach nv"),
                None,
            )
            if not target_sheet:
                return []
            ws = wb[target_sheet]
            rows_iter = ws.iter_rows(values_only=True)
            header_row = next(rows_iter, None)
            if not header_row:
                return []

            # Map column indices theo tên tiêu đề chuẩn hóa (bỏ hoàn toàn CCCD, BHXH và các cột rác không tên)
            col_map: dict[str, int] = {}
            field_aliases = {
                "stt": "stt",
                "ma nv": "ma_nv",
                "ten nv": "ho_ten",
                "bo phan": "bo_phan",
                "ngay bat dau": "ngay_bat_dau",
                "nguon tuyen dung": "nguon_tuyen_dung",
                "vi tri": "vi_tri",
                "cap bac": "cap_bac",
                "gioi tinh": "gioi_tinh",
                "ngay sinh": "ngay_sinh",
                "hon nhan": "hon_nhan",
                "dan toc": "dan_toc",
                "ton giao": "ton_giao",
                "trinh do": "trinh_do",
                "email": "email",
                "sdt": "sdt",
                "so duong": "so_duong",
                "quan/huyen": "quan_huyen",
                "tinh/tp": "tinh_tp",
                "ngay thu viec": "ngay_thu_viec",
                "ket thuc thu viec": "ket_thuc_thu_viec",
                "trang thai tv": "trang_thai_tv",
                "ngay ky hd": "ngay_ky_hd",
                "loai hd": "loai_hd",
                "het han hd": "het_han_hd",
                "trang thai cv": "trang_thai_cv",
                "ngay nghi viec": "ngay_nghi_viec",
                "ly do nghi viec": "ly_do_nghi_viec",
            }
            for idx, h in enumerate(header_row):
                h_norm = strip_accents(str(h or "")).strip()
                if not h_norm or h_norm in FORBIDDEN_PII_COLS_NORM:
                    continue
                if h_norm in field_aliases:
                    col_map[field_aliases[h_norm]] = idx

            if "ma_nv" not in col_map:
                return []

            date_fields = {
                "ngay_bat_dau",
                "ngay_sinh",
                "ngay_thu_viec",
                "ket_thuc_thu_viec",
                "ngay_ky_hd",
                "het_han_hd",
                "ngay_nghi_viec",
            }
            staff_rows: list[dict[str, Any]] = []
            for row in rows_iter:
                ma_nv = _clean_ma_nv(row[col_map["ma_nv"]] if col_map["ma_nv"] < len(row) else None)
                if not ma_nv:
                    continue

                rec: dict[str, Any] = {}
                for fname, cidx in col_map.items():
                    val = row[cidx] if cidx < len(row) else None
                    if val is None or str(val).strip() in ("#VALUE!", "#NAME?", "#REF!", "#N/A"):
                        rec[fname] = ""
                    elif fname == "ma_nv":
                        rec[fname] = ma_nv
                    elif fname in date_fields:
                        rec[fname] = _parse_single_date_iso(val, prefer_dmy=True)
                    else:
                        s_val = str(val).strip()
                        if fname == "stt" and s_val.endswith(".0"):
                            s_val = s_val[:-2]
                        rec[fname] = s_val

                # Đảm bảo tuyệt đối không có CCCD/BHXH
                rec.pop("cccd", None)
                rec.pop("bhxh", None)

                vi_tri_norm = strip_accents(rec.get("vi_tri", "")).strip()
                rec["nhom_cham_cong"] = "truc_tiep" if vi_tri_norm in TRUC_TIEP_POSITIONS_NORM else "van_phong"
                staff_rows.append(rec)

            return staff_rows
        finally:
            wb.close()


def _merge_duplicate_punches(punch_mins: list[int], gap_min: int = 5) -> list[int]:
    """Gộp các lượt quẹt đúp cách nhau <= 5 phút (VD 12:58 | 12:58 -> 12:58)."""
    if not punch_mins:
        return []
    uniq = sorted(punch_mins)
    merged = [uniq[0]]
    for m in uniq[1:]:
        if m - merged[-1] > gap_min:
            merged.append(m)
    return merged


def evaluate_attendance_and_overtime(
    ma_nv: str,
    ngay: str,
    raw_punches: list[int],
    hr_info: dict[str, Any],
    dk_list: list[dict[str, Any]],
    nguon_file: str,
) -> dict[str, Any]:
    """Tính toán 100% deterministic trạng thái chấm công & đối chiếu tăng ca (song song gio_tc_dk & gio_tc_thuc_te)."""
    nhom = hr_info.get("nhom_cham_cong", "van_phong")
    punches = _merge_duplicate_punches(raw_punches, gap_min=5)
    punches_str = " | ".join(_fmt_min(m) for m in punches)

    vao_sang: int | None = None
    ra_trua: int | None = None
    vao_chieu: int | None = None
    ra_chieu: int | None = None
    warnings: list[str] = []

    if nhom == "truc_tiep":
        moc_tc = 16 * 60 + 30  # 16:30
        s1 = [m for m in punches if m < 10 * 60]
        s2 = [m for m in punches if 10 * 60 <= m <= 12 * 60 + 25]
        s3 = [m for m in punches if 12 * 60 + 26 <= m <= 14 * 60 + 30]
        s4 = [m for m in punches if m > 14 * 60 + 30]

        if s1:
            vao_sang = s1[0]
            if vao_sang > 7 * 60:
                warnings.append("Đi trễ sáng")
        else:
            warnings.append("Chưa chấm công vào ca sáng")

        if s2:
            ra_trua = s2[0]
            if ra_trua < 11 * 60 + 30:
                warnings.append("Về sớm trưa")
        else:
            warnings.append("Chưa chấm công kết thúc ca sáng")

        if s3:
            vao_chieu = s3[0]
            if vao_chieu > 13 * 60:
                warnings.append("Vào trễ chiều")
        else:
            warnings.append("Chưa chấm công vào ca chiều")

        if s4:
            ra_chieu = s4[-1]
            if ra_chieu < 16 * 60 + 30:
                warnings.append("Về sớm chiều")
        else:
            warnings.append("Chưa chấm công kết thúc ca chiều")
    else:
        moc_tc = 17 * 60 + 30  # 17:30 (nghỉ 30p từ 17:00-17:30)
        s1 = [m for m in punches if m < 12 * 60]
        s4 = [m for m in punches if m >= 12 * 60]

        if s1:
            vao_sang = s1[0]
            if vao_sang > 7 * 60 + 30:
                warnings.append("Đi trễ sáng")
        else:
            warnings.append("Chưa chấm công vào ca sáng")

        if s4:
            ra_chieu = s4[-1]
            if ra_chieu < 17 * 60:
                warnings.append("Về sớm chiều")
        else:
            warnings.append("Chưa chấm công kết thúc ca chiều")

    trang_thai_cc = "Đủ công đúng giờ" if not warnings else "; ".join(warnings)
    checkin_min = punches[0] if punches else None
    checkout_min = ra_chieu

    # Đối chiếu phiếu ĐK tăng ca (hr_tang_ca_dk)
    has_dk = bool(dk_list)
    gio_tc_dk = round(sum(float(x.get("so_gio_dk") or 0.0) for x in dk_list), 2) if has_dk else 0.0
    so_phieu_tc = "; ".join(dict.fromkeys(x["so_phieu"] for x in dk_list if x.get("so_phieu")))
    noi_dung_tc = "; ".join(dict.fromkeys(x["noi_dung"] for x in dk_list if x.get("noi_dung")))
    khung_list = [
        f"{x['tu_gio']}-{x['den_gio']}"
        for x in dk_list
        if x.get("tu_gio") or x.get("den_gio")
    ]
    khung_tc_dk = "; ".join(dict.fromkeys(khung_list))
    tu_mins = [x["tu_min"] for x in dk_list if x.get("tu_min") is not None]
    den_mins = [x["den_min"] for x in dk_list if x.get("den_min") is not None]
    gio_dk_tu_min = min(tu_mins) if tu_mins else None
    gio_dk_den_min = max(den_mins) if den_mins else None

    # Tính giờ tăng ca thực tế từ vân tay
    is_full_day_ot = bool(
        has_dk
        and gio_dk_tu_min is not None
        and gio_dk_den_min is not None
        and gio_dk_tu_min <= 9 * 60
        and gio_dk_den_min >= 15 * 60
    )
    if is_full_day_ot:
        if checkin_min is not None and checkout_min is not None and checkout_min > checkin_min:
            dur_h = (checkout_min - checkin_min) / 60.0
            if dur_h > 5.0:
                dur_h -= 1.5
            gio_tc_thuc_te = round(max(0.0, dur_h), 2)
        else:
            gio_tc_thuc_te = 0.0
    else:
        if checkout_min is not None and checkout_min > moc_tc:
            raw_h = (checkout_min - moc_tc) / 60.0
            if has_dk:
                gio_tc_thuc_te = round(raw_h, 2)
            else:
                gio_tc_thuc_te = round(raw_h, 2) if raw_h >= 1.0 else 0.0
        else:
            gio_tc_thuc_te = 0.0

    chenh_lech_tc = round(gio_tc_thuc_te - gio_tc_dk, 2)

    if has_dk:
        if checkout_min is None:
            trang_thai_tc = "Có ĐK tăng ca nhưng chưa chấm công kết thúc ca chiều"
        elif gio_dk_den_min is not None and checkout_min < gio_dk_den_min - 10:
            trang_thai_tc = "Về sớm hơn giờ ĐK tăng ca"
        elif gio_dk_den_min is not None and checkout_min >= gio_dk_den_min + 60:
            trang_thai_tc = "Tăng ca vượt giờ đăng ký"
        else:
            trang_thai_tc = "Khớp đủ giờ tăng ca"
    else:
        if checkout_min is not None and checkout_min >= moc_tc + 60:
            trang_thai_tc = "Tăng ca chưa đăng ký"
        else:
            trang_thai_tc = "Không tăng ca"

    return {
        "ngay": ngay,
        "ma_nv": ma_nv,
        "ho_ten": hr_info.get("ho_ten", ""),
        "bo_phan": hr_info.get("bo_phan", ""),
        "vi_tri": hr_info.get("vi_tri", ""),
        "cap_bac": hr_info.get("cap_bac", ""),
        "trang_thai_cv": hr_info.get("trang_thai_cv", ""),
        "nhom_cham_cong": nhom,
        "check_in": _fmt_min(checkin_min),
        "vao_sang": _fmt_min(vao_sang),
        "ra_trua": _fmt_min(ra_trua),
        "vao_chieu": _fmt_min(vao_chieu),
        "ra_chieu": _fmt_min(ra_chieu),
        "check_out": _fmt_min(checkout_min),
        "so_luot_goc": len(raw_punches),
        "so_luot_hop_le": len(punches),
        "cac_luot_quet": punches_str,
        "trang_thai_cham_cong": trang_thai_cc,
        "gio_tc_dk": gio_tc_dk,
        "gio_tc_thuc_te": gio_tc_thuc_te,
        "chenh_lech_tc": chenh_lech_tc,
        "khung_tc_dk": khung_tc_dk,
        "so_phieu_tc": so_phieu_tc,
        "noi_dung_tc": noi_dung_tc,
        "trang_thai_tang_ca": trang_thai_tc,
        "nguon_file": nguon_file,
    }


def _extract_month_from_filename(name: str) -> int | None:
    m = re.search(r"thang\s*(\d{1,2})", strip_accents(name))
    if m:
        val = int(m.group(1))
        if 1 <= val <= 12:
            return val
    return None


def parse_bang_cong_van_tay_dir(
    bc_dir: Path,
    hr_map: dict[str, dict[str, Any]],
    dk_by_key: dict[tuple[str, str], list[dict[str, Any]]],
) -> list[dict[str, Any]]:
    """Đọc toàn bộ file .xlsx/.xlsm trong BẢNG CÔNG TRỰC TIẾP (chỉ tab VAN TAY), khử trùng (ma_nv, ngay), tính sẵn chấm công + tăng ca."""
    if not bc_dir.exists() or not hr_map:
        return []

    files = [
        f
        for f in bc_dir.iterdir()
        if f.is_file() and not f.name.startswith("~$") and f.suffix.lower() in (".xlsx", ".xlsm")
    ]
    # Sắp xếp sao cho file thường xử lý trước, file có 'chuan' và mtime mới hơn ghi đè sau cùng
    files.sort(key=lambda f: (1 if "chuan" in strip_accents(f.name) else 0, f.stat().st_mtime))

    raw_by_key: dict[tuple[str, str], tuple[list[int], str]] = {}

    for fp in files:
        exp_month = _extract_month_from_filename(fp.name)
        try:
            with tempfile.TemporaryDirectory() as td:
                tmp_fp = _copy_to_temp(fp, Path(td))
                wb = load_workbook(tmp_fp, read_only=True, data_only=True)
                try:
                    vt_sheet = next((s for s in wb.sheetnames if strip_accents(s).strip() == "van tay"), None)
                    if not vt_sheet:
                        continue
                    ws = wb[vt_sheet]
                    rows_iter = ws.iter_rows(values_only=True)
                    top3 = [next(rows_iter, None) for _ in range(3)]
                    if not top3[1]:
                        continue
                    r2_norm = [strip_accents(str(c or "")).strip() for c in top3[1][:14]]

                    # Nhận diện Layout A (Tháng 11-12: có cột 'cac luot quet' hoặc 'check in som nhat')
                    is_layout_a = any("cac luot quet" in c or "check in" in c for c in r2_norm)

                    if is_layout_a:
                        idx_ngay = next((i for i, c in enumerate(r2_norm) if c == "ngay" and i >= 2), 2)
                        idx_manv = next((i for i, c in enumerate(r2_norm) if c == "ma nv"), 4)
                        idx_ci = next((i for i, c in enumerate(r2_norm) if "check in" in c), 7)
                        idx_co = next((i for i, c in enumerate(r2_norm) if "check out" in c), 8)
                        idx_punches = next((i for i, c in enumerate(r2_norm) if "cac luot quet" in c), 11)

                        # top3[2] là dòng dữ liệu đầu tiên của Layout A
                        first_rows = [top3[2]] if top3[2] else []
                        for row in first_rows:
                            _ingest_vt_layout_a_row(row, idx_ngay, idx_manv, idx_ci, idx_co, idx_punches, exp_month, fp.name, hr_map, raw_by_key)
                        for row in rows_iter:
                            _ingest_vt_layout_a_row(row, idx_ngay, idx_manv, idx_ci, idx_co, idx_punches, exp_month, fp.name, hr_map, raw_by_key)
                    else:
                        # Layout B (Tháng 5-10: C2=MÃ NV, C3=NGÀY (datetime), C4..C13=các lần quẹt time)
                        idx_manv = next((i for i, c in enumerate(r2_norm) if c == "ma nv"), 2)
                        idx_ngay = 3
                        for row in rows_iter:
                            if not row or len(row) <= idx_ngay:
                                continue
                            ma_nv = _clean_ma_nv(row[idx_manv])
                            if ma_nv not in hr_map:
                                continue
                            ngay_iso = _parse_single_date_iso(row[idx_ngay], prefer_dmy=True, expected_month=exp_month)
                            if not re.match(r"^\d{4}-\d{2}-\d{2}$", ngay_iso):
                                continue
                            p_mins: list[int] = []
                            for cell in row[4:16]:
                                pm = _parse_time_to_min(cell)
                                if pm is not None:
                                    p_mins.append(pm)
                            if p_mins:
                                raw_by_key[(ma_nv, ngay_iso)] = (p_mins, fp.name)
                finally:
                    wb.close()
        except Exception:
            continue

    # Nối lượt quẹt tăng ca xuyên đêm (00:00-04:59 của ngày D khi ngày D-1 thiếu checkout chiều) về ngày D-1 dưới dạng m + 1440
    for (ma_nv, ngay_iso) in sorted(list(raw_by_key.keys()), key=lambda x: (x[0], x[1])):
        p_mins, fname = raw_by_key[(ma_nv, ngay_iso)]
        early_overnight = [m for m in p_mins if m < 5 * 60]
        if not early_overnight:
            continue
        try:
            prev_iso = (dt.date.fromisoformat(ngay_iso) - dt.timedelta(days=1)).strftime("%Y-%m-%d")
        except ValueError:
            continue
        prev_entry = raw_by_key.get((ma_nv, prev_iso))
        if not prev_entry:
            continue
        prev_mins, prev_fname = prev_entry
        # Chỉ nối nếu ngày D-1 chưa có lượt checkout chiều (>= 16:00)
        if prev_mins and max(prev_mins) < 16 * 60:
            moved = [m + 24 * 60 for m in early_overnight]
            remaining = [m for m in p_mins if m >= 5 * 60]
            raw_by_key[(ma_nv, prev_iso)] = (prev_mins + moved, prev_fname)
            if remaining:
                raw_by_key[(ma_nv, ngay_iso)] = (remaining, fname)

    results: list[dict[str, Any]] = []
    for (ma_nv, ngay_iso), (p_mins, fname) in sorted(raw_by_key.items(), key=lambda x: (x[0][1], x[0][0])):
        rec = evaluate_attendance_and_overtime(
            ma_nv=ma_nv,
            ngay=ngay_iso,
            raw_punches=p_mins,
            hr_info=hr_map[ma_nv],
            dk_list=dk_by_key.get((ma_nv, ngay_iso), []),
            nguon_file=fname,
        )
        results.append(rec)
    return results


def _ingest_vt_layout_a_row(
    row: tuple[Any, ...],
    idx_ngay: int,
    idx_manv: int,
    idx_ci: int,
    idx_co: int,
    idx_punches: int,
    exp_month: int | None,
    fname: str,
    hr_map: dict[str, dict[str, Any]],
    raw_by_key: dict[tuple[str, str], tuple[list[int], str]],
) -> None:
    if not row or len(row) <= idx_manv:
        return
    ma_nv = _clean_ma_nv(row[idx_manv])
    if ma_nv not in hr_map:
        return
    ngay_iso = _parse_single_date_iso(row[idx_ngay] if idx_ngay < len(row) else None, prefer_dmy=True, expected_month=exp_month)
    if not re.match(r"^\d{4}-\d{2}-\d{2}$", ngay_iso):
        return
    p_mins: list[int] = []
    raw_p = row[idx_punches] if idx_punches < len(row) else None
    if raw_p is not None and str(raw_p).strip():
        for part in re.split(r"[|,;/]+", str(raw_p)):
            pm = _parse_time_to_min(part.strip())
            if pm is not None:
                p_mins.append(pm)
    if not p_mins:
        for idx_t in (idx_ci, idx_co):
            if idx_t < len(row):
                pm = _parse_time_to_min(row[idx_t])
                if pm is not None:
                    p_mins.append(pm)
    if p_mins:
        raw_by_key[(ma_nv, ngay_iso)] = (p_mins, fname)


def parse_ke_hoach_tuan_workbook(
    fp: Path,
    hr_map: dict[str, dict[str, Any]],
) -> tuple[list[dict[str, Any]], list[dict[str, Any]], list[dict[str, Any]]]:
    """Đọc file Báo cáo Kế hoạch Tuần... -> (kh_du_an, kh_quy_dinh_tuan, kh_ke_hoach_tuan)."""
    hr_by_name = {strip_accents(v.get("ho_ten", "")).strip(): v for v in hr_map.values() if v.get("ho_ten")}

    du_an_rows: list[dict[str, Any]] = []
    quy_dinh_rows: list[dict[str, Any]] = []
    task_rows: list[dict[str, Any]] = []

    with tempfile.TemporaryDirectory() as td:
        tmp_fp = _copy_to_temp(fp, Path(td))
        wb = load_workbook(tmp_fp, read_only=True, data_only=True)
        try:
            for sname in wb.sheetnames:
                ws = wb[sname]
                s_clean = sname.strip()
                s_norm = strip_accents(s_clean)
                all_rows = list(ws.iter_rows(values_only=True))
                if not all_rows:
                    continue

                if "danh muc" in s_norm or "huong dan" in s_norm:
                    seen_da: set[str] = set()
                    for r in all_rows[4:]:
                        # Cols B-D (idx 1..3): Trạng thái hoặc 5 bước hướng dẫn
                        c1 = str(r[1] or "").strip() if len(r) > 1 else ""
                        c2 = str(r[2] or "").strip() if len(r) > 2 else ""
                        c3 = str(r[3] or "").strip() if len(r) > 3 else ""
                        if c1 and c1.upper() not in ("STT", "HƯỚNG DẪN QUY TRÌNH THỰC HIỆN VÀ NGUYÊN TẮC BÁO CÁO"):
                            if c2 or c3:
                                quy_dinh_rows.append(
                                    {
                                        "loai": "trang_thai" if c1.isdigit() else "quy_trinh",
                                        "muc": c2 or c1,
                                        "noi_dung": c3,
                                    }
                                )
                        # Cols F-H (idx 5..7): Danh mục Dự án
                        ma_da = str(r[5] or "").strip() if len(r) > 5 else ""
                        ten_da = str(r[6] or "").strip() if len(r) > 6 else ""
                        pham_vi = str(r[7] or "").strip() if len(r) > 7 else ""
                        if ma_da and strip_accents(ma_da) != "ma da" and ma_da not in seen_da:
                            seen_da.add(ma_da)
                            du_an_rows.append(
                                {
                                    "ma_da": ma_da,
                                    "ten_du_an": ten_da,
                                    "pham_vi": pham_vi,
                                }
                            )
                    continue

                # Nhận diện mẫu Cẩm Ly / file cá nhân (có header 'Dự án thực hiện' / 'Tên công việc (Chi tiết công việc)') vs mẫu mới 'KẾ HOẠCH TUẦN'
                hdr_idx = -1
                is_legacy_kpi = False
                tuan_bao_cao = ""
                nguoi_lap_meta = ""
                for idx, r in enumerate(all_rows[:12]):
                    joined = " ".join(strip_accents(str(c or "")) for c in r[:12])
                    if "tuan bao cao" in joined:
                        for c in r[:10]:
                            if c and "tuan bao cao" in strip_accents(str(c)):
                                raw_t = str(c).strip()
                                tuan_bao_cao = re.sub(r"^(?:tuần|tuan)\s*(?:báo\s*cáo|bao\s*cao)\s*:\s*", "", raw_t, flags=re.IGNORECASE).strip() or raw_t
                                break
                    if "nguoi lap" in joined and not nguoi_lap_meta:
                        for c in r[:12]:
                            if c and "nguoi lap" in strip_accents(str(c)):
                                raw_nl = re.sub(r"^(?:người|nguoi)\s*(?:lập|lap)\s*:\s*", "", str(c).strip(), flags=re.IGNORECASE).strip()
                                nguoi_lap_meta = raw_nl.split("-")[0].strip()
                                break
                    if "ten cong viec" in joined and ("ngay bat dau" in joined or "ngay thuc hien" in joined):
                        hdr_idx = idx
                        is_legacy_kpi = "ngay thuc hien" in joined
                        break

                if hdr_idx < 0:
                    continue

                # Chuẩn hóa tên tab nhân sự: nếu tên sheet chung chung (Sheet1, Trang tính1...) -> lấy từ tên file sau dấu '_' hoặc Người lập / Người thực hiện
                tab_nhan_su = s_clean.rstrip(".").strip()
                is_generic_sheet = bool(
                    re.fullmatch(r"(?:sheet\s*\d+|trang\s*tinh\s*\d+|ke\s*hoach.*|bao\s*cao.*)", s_norm)
                )
                if is_generic_sheet:
                    fname_clean = _nfc(fp.stem).strip()
                    cand_name = ""
                    if "_" in fname_clean:
                        cand_name = fname_clean.split("_")[-1].strip()
                    if not cand_name and nguoi_lap_meta:
                        cand_name = nguoi_lap_meta
                    if not cand_name and is_legacy_kpi:
                        for rr in all_rows[hdr_idx + 1 : hdr_idx + 6]:
                            if len(rr) > 4 and rr[4] and str(rr[4]).strip():
                                cand_name = str(rr[4]).strip()
                                break
                    if cand_name:
                        tab_nhan_su = cand_name.rstrip(".").strip()

                tab_norm = strip_accents(tab_nhan_su).strip()
                tab_hr = hr_by_name.get(tab_norm, {})
                if not tab_hr and tab_norm:
                    # Fallback khớp theo tên đầy đủ chứa tab_norm (VD: 'Cẩm Ly' -> 'NGUYỄN THỊ CẨM LY')
                    for k_name, v_hr in hr_by_name.items():
                        if k_name.endswith(tab_norm) or tab_norm in k_name:
                            tab_hr = v_hr
                            break

                # Nhận diện vị trí cột phiếu nhập / phiếu xuất trên dòng header (nếu có)
                hdr_cells = [strip_accents(str(c or "")).strip().lower() for c in all_rows[hdr_idx]]
                idx_phieu_nhap = next((ci for ci, cv in enumerate(hdr_cells) if "phieu nhap" in cv), -1)
                idx_phieu_xuat = next((ci for ci, cv in enumerate(hdr_cells) if "phieu xuat" in cv), -1)
                cur_tuan_col = ""

                for r in all_rows[hdr_idx + 1 :]:
                    if not any(c is not None and str(c).strip() != "" for c in r[:12]):
                        continue
                    if is_legacy_kpi:
                        row_prefix_norm = " ".join(strip_accents(str(c or "")) for c in r[:4])
                        if "tong cong" in row_prefix_norm or "danh gia chung" in row_prefix_norm:
                            continue
                        raw_tuan_cell = str(r[0] or "").strip() if len(r) > 0 else ""
                        if raw_tuan_cell:
                            cur_tuan_col = raw_tuan_cell
                        du_an = str(r[2] or "").strip() if len(r) > 2 else ""
                        ten_cv = str(r[3] or "").strip() if len(r) > 3 else ""
                        if not ten_cv:
                            continue
                        nguoi_pt = str(r[4] or "").strip() if len(r) > 4 else ""
                        if not nguoi_pt:
                            nguoi_pt = tab_nhan_su
                        nguoi_ht = str(r[5] or "").strip() if len(r) > 5 else ""
                        ngay_bd = _parse_single_date_iso(r[6] if len(r) > 6 else None, prefer_dmy=True)
                        ngay_kt = ngay_bd
                        trang_thai = str(r[7] or "").strip() if len(r) > 7 else ""
                        raw_pct = r[8] if len(r) > 8 else None
                        try:
                            pct = round(float(raw_pct) * (100 if float(raw_pct) <= 1.0 else 1), 1) if raw_pct is not None and str(raw_pct).strip() != "" else None
                        except Exception:
                            pct = None
                        ghi_chu_parts: list[str] = []
                        base_gc = str(r[9] or "").strip() if len(r) > 9 else ""
                        if base_gc:
                            ghi_chu_parts.append(base_gc)
                        if idx_phieu_nhap >= 0 and len(r) > idx_phieu_nhap:
                            pn_val = str(r[idx_phieu_nhap] if r[idx_phieu_nhap] is not None else "").strip()
                            if pn_val:
                                ghi_chu_parts.append(f"Phiếu nhập: {re.sub(r'\\.0$', '', pn_val)}")
                        if idx_phieu_xuat >= 0 and len(r) > idx_phieu_xuat:
                            px_val = str(r[idx_phieu_xuat] if r[idx_phieu_xuat] is not None else "").strip()
                            if px_val:
                                ghi_chu_parts.append(f"Phiếu xuất: {re.sub(r'\\.0$', '', px_val)}")
                        ghi_chu = " | ".join(ghi_chu_parts)
                        row_tuan = tuan_bao_cao or cur_tuan_col
                        if cur_tuan_col and tuan_bao_cao and strip_accents(cur_tuan_col) not in strip_accents(tuan_bao_cao):
                            row_tuan = f"{cur_tuan_col} — {tuan_bao_cao}"
                        task_rows.append(
                            {
                                "tab_nhan_su": tab_nhan_su,
                                "ma_nv": tab_hr.get("ma_nv", ""),
                                "vi_tri": tab_hr.get("vi_tri", ""),
                                "trang_thai_cv": tab_hr.get("trang_thai_cv", ""),
                                "tuan_bao_cao": row_tuan,
                                "ten_cong_viec": ten_cv,
                                "nguoi_phu_trach": nguoi_pt,
                                "nguoi_ho_tro": nguoi_ht,
                                "du_an": du_an,
                                "ngay_bat_dau": ngay_bd,
                                "ngay_ket_thuc": ngay_kt,
                                "so_ngay": 1,
                                "phu_thuoc": "",
                                "trang_thai": trang_thai,
                                "tien_do_pct": pct,
                                "trang_thai_ban_giao": "",
                                "con_lai_ngay": "",
                                "ghi_chu": ghi_chu,
                            }
                        )
                    else:
                        ten_cv = str(r[0] or "").strip() if len(r) > 0 else ""
                        if not ten_cv or "tong cong" in strip_accents(ten_cv):
                            continue
                        nguoi_pt = str(r[1] or "").strip() if len(r) > 1 else tab_nhan_su
                        ngay_bd = _parse_single_date_iso(r[2] if len(r) > 2 else None, prefer_dmy=True)
                        ngay_kt = _parse_single_date_iso(r[3] if len(r) > 3 else None, prefer_dmy=True)
                        raw_sn = r[4] if len(r) > 4 else None
                        try:
                            so_ngay = int(float(raw_sn)) if raw_sn is not None and str(raw_sn).strip() != "" else None
                        except Exception:
                            so_ngay = None
                        du_an = str(r[5] or "").strip() if len(r) > 5 else ""
                        phu_thuoc = str(r[6] or "").strip() if len(r) > 6 else ""
                        trang_thai = str(r[7] or "").strip() if len(r) > 7 else ""
                        if strip_accents(trang_thai) == "dang lam":
                            trang_thai = "Đang thực hiện"
                        ban_giao = str(r[8] or "").strip() if len(r) > 8 else ""
                        con_lai = str(r[9] or "").strip() if len(r) > 9 else ""
                        ghi_chu = str(r[10] or "").strip() if len(r) > 10 else ""
                        task_rows.append(
                            {
                                "tab_nhan_su": tab_nhan_su,
                                "ma_nv": tab_hr.get("ma_nv", ""),
                                "vi_tri": tab_hr.get("vi_tri", ""),
                                "trang_thai_cv": tab_hr.get("trang_thai_cv", ""),
                                "tuan_bao_cao": tuan_bao_cao,
                                "ten_cong_viec": ten_cv,
                                "nguoi_phu_trach": nguoi_pt,
                                "nguoi_ho_tro": "",
                                "du_an": du_an,
                                "ngay_bat_dau": ngay_bd,
                                "ngay_ket_thuc": ngay_kt,
                                "so_ngay": so_ngay,
                                "phu_thuoc": phu_thuoc,
                                "trang_thai": trang_thai,
                                "tien_do_pct": 100.0 if strip_accents(trang_thai) == "hoan thanh" else None,
                                "trang_thai_ban_giao": ban_giao,
                                "con_lai_ngay": con_lai,
                                "ghi_chu": ghi_chu,
                            }
                        )
        finally:
            wb.close()

    return du_an_rows, quy_dinh_rows, task_rows


def _write_table_from_dicts(
    cur: sqlite3.Cursor,
    table_name: str,
    sheet_name: str,
    source_file: str,
    columns: list[tuple[str, str]],
    rows: list[dict[str, Any]],
    now_iso: str,
) -> int:
    cur.execute(f'DROP TABLE IF EXISTS "{table_name}"')
    col_defs = ['"_row_id" INTEGER PRIMARY KEY AUTOINCREMENT']
    for cname, ctype in columns:
        col_defs.append(f'"{cname}" {ctype}')
    col_defs.append('"_search_norm" TEXT')
    cur.execute(f'CREATE TABLE "{table_name}" ({", ".join(col_defs)})')

    if rows:
        col_names = [c[0] for c in columns] + ["_search_norm"]
        placeholders = ", ".join(["?"] * len(col_names))
        col_sql = ", ".join(f'"{c}"' for c in col_names)
        batch = []
        for r in rows:
            vals = [r.get(c[0]) for c in columns]
            search_str = strip_accents(" ".join(str(v) for v in vals if v is not None and str(v).strip() != ""))
            vals.append(search_str)
            batch.append(tuple(vals))
        cur.executemany(f'INSERT INTO "{table_name}" ({col_sql}) VALUES ({placeholders})', batch)

    cols_meta = [{"name": c[0], "type": c[1]} for c in columns]
    cur.execute(
        """
        INSERT OR REPLACE INTO _catalog_tables
        (table_name, sheet_name, source_file, row_count, columns_json, synced_at)
        VALUES (?, ?, ?, ?, ?, ?)
        """,
        (
            table_name,
            sheet_name,
            source_file,
            len(rows),
            json.dumps(cols_meta, ensure_ascii=False),
            now_iso,
        ),
    )
    return len(rows)


def resolve_hr_root_dir() -> Path | None:
    """Tìm thư mục HỒ SƠ NHÂN SỰ PHÒNG KHO trên LAN (Windows) hoặc data/drive_cache (Cloud/Linux)."""
    candidates = [
        Path(r"Z:\04-KHO\HỒ SƠ NHÂN SỰ PHÒNG KHO"),
        Path(r"\\172.18.100.60\working ddcvt\04-KHO\HỒ SƠ NHÂN SỰ PHÒNG KHO"),
        DATA_DIR / "drive_cache" / "HỒ SƠ NHÂN SỰ PHÒNG KHO",
    ]
    for c in candidates:
        try:
            if c.exists() and c.is_dir():
                return c
        except Exception:
            continue
    return None


def sync_hr_v2_suite(data_engine: Any, download_tang_ca: bool = True) -> dict[str, Any]:
    """Chạy toàn bộ pipeline v2.2.0: Quản Lý Nhân Sự + BẢNG CÔNG TRỰC TIẾP (VAN TAY) + Google Sheet Tăng ca + Kế hoạch Tuần."""
    hr_root = resolve_hr_root_dir()

    # 1. Tải Google Sheet Tăng ca (gid=514599121) — chạy NGOÀI _lock
    tang_ca_rows = fetch_tang_ca_csv_rows(download=download_tang_ca)
    dk_by_key: dict[tuple[str, str], list[dict[str, Any]]] = {}
    for tc in tang_ca_rows:
        if tc.get("ma_nv") and tc.get("ngay"):
            dk_by_key.setdefault((tc["ma_nv"], tc["ngay"]), []).append(tc)

    # 2. Parse các file Excel trong HỒ SƠ NHÂN SỰ PHÒNG KHO — chạy NGOÀI _lock
    staff_rows: list[dict[str, Any]] = []
    cham_cong_rows: list[dict[str, Any]] = []
    du_an_rows: list[dict[str, Any]] = []
    quy_dinh_rows: list[dict[str, Any]] = []
    task_rows: list[dict[str, Any]] = []
    qlns_file: Path | None = None
    kht_by_key: dict[str, Path] = {}

    if hr_root:
        for fp in sorted(hr_root.iterdir(), key=lambda p: p.name.lower()):
            if not fp.is_file() or fp.name.startswith("~$") or fp.suffix.lower() not in (".xlsx", ".xlsm"):
                continue
            name_nfc_norm = strip_accents(_nfc(fp.name)).strip()
            if "quan ly nhan su" in name_nfc_norm:
                qlns_file = fp
            elif "bao cao ke hoach tuan" in name_nfc_norm:
                # Gom theo tên file gốc (loại hậu tố AutoRecovered) để nạp TẤT CẢ file tổng + file cá nhân (_Đỗ Anh Kiệt...)
                base_key = re.sub(r"\s*\(autorecovered[^)]*\)", "", strip_accents(_nfc(fp.stem)).strip(), flags=re.IGNORECASE).strip()
                prev = kht_by_key.get(base_key)
                if prev is None or fp.stat().st_mtime > prev.stat().st_mtime:
                    kht_by_key[base_key] = fp

        if qlns_file:
            staff_rows = parse_qlns_workbook(qlns_file)

        hr_map = {r["ma_nv"]: r for r in staff_rows if r.get("ma_nv")}

        bc_dir = hr_root / "BẢNG CÔNG TRỰC TIẾP"
        if bc_dir.exists() and hr_map:
            cham_cong_rows = parse_bang_cong_van_tay_dir(bc_dir, hr_map, dk_by_key)

        kht_files = sorted(kht_by_key.values(), key=lambda p: p.name.lower())
        seen_da_keys: set[str] = set()
        seen_qd_keys: set[tuple[str, str]] = set()
        for kf in kht_files:
            da_part, qd_part, t_part = parse_ke_hoach_tuan_workbook(kf, hr_map)
            for d_r in da_part:
                dk = str(d_r.get("ma_da") or "")
                if dk and dk not in seen_da_keys:
                    seen_da_keys.add(dk)
                    du_an_rows.append(d_r)
            for q_r in qd_part:
                qk = (str(q_r.get("loai") or ""), str(q_r.get("muc") or ""))
                if qk not in seen_qd_keys:
                    seen_qd_keys.add(qk)
                    quy_dinh_rows.append(q_r)
            task_rows.extend(t_part)
    else:
        kht_files = []

    if not staff_rows and not tang_ca_rows and not task_rows:
        return {"ok": False, "skipped": True, "reason": "no_hr_v2_sources"}

    # 3. Ghi nhanh vào SQLite bên trong data_engine._lock
    now_iso = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    counts: dict[str, int] = {}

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

            if staff_rows:
                hr_cols = [
                    ("stt", "TEXT"),
                    ("ma_nv", "TEXT"),
                    ("ho_ten", "TEXT"),
                    ("bo_phan", "TEXT"),
                    ("vi_tri", "TEXT"),
                    ("cap_bac", "TEXT"),
                    ("nhom_cham_cong", "TEXT"),
                    ("trang_thai_cv", "TEXT"),
                    ("gioi_tinh", "TEXT"),
                    ("ngay_sinh", "TEXT"),
                    ("ngay_bat_dau", "TEXT"),
                    ("nguon_tuyen_dung", "TEXT"),
                    ("hon_nhan", "TEXT"),
                    ("dan_toc", "TEXT"),
                    ("ton_giao", "TEXT"),
                    ("trinh_do", "TEXT"),
                    ("email", "TEXT"),
                    ("sdt", "TEXT"),
                    ("so_duong", "TEXT"),
                    ("quan_huyen", "TEXT"),
                    ("tinh_tp", "TEXT"),
                    ("ngay_thu_viec", "TEXT"),
                    ("ket_thuc_thu_viec", "TEXT"),
                    ("trang_thai_tv", "TEXT"),
                    ("ngay_ky_hd", "TEXT"),
                    ("loai_hd", "TEXT"),
                    ("het_han_hd", "TEXT"),
                    ("ngay_nghi_viec", "TEXT"),
                    ("ly_do_nghi_viec", "TEXT"),
                ]
                counts["hr_nhan_su"] = _write_table_from_dicts(
                    cur,
                    "hr_nhan_su",
                    "Hồ sơ Nhân sự Phòng Kho (Quản Lý Nhân Sự)",
                    f"LAN: {qlns_file.name}" if qlns_file else "Quản Lý Nhân Sự",
                    hr_cols,
                    staff_rows,
                    now_iso,
                )

            if tang_ca_rows:
                tc_cols = [
                    ("so_phieu", "TEXT"),
                    ("ngay", "TEXT"),
                    ("ma_nv", "TEXT"),
                    ("ho_ten", "TEXT"),
                    ("ma_ct", "TEXT"),
                    ("ten_ct", "TEXT"),
                    ("tu_gio", "TEXT"),
                    ("den_gio", "TEXT"),
                    ("noi_dung", "TEXT"),
                    ("so_gio_dk", "REAL"),
                ]
                counts["hr_tang_ca_dk"] = _write_table_from_dicts(
                    cur,
                    "hr_tang_ca_dk",
                    "Đăng ký Tăng ca Kho (Google Sheet Nhập liệu)",
                    "Google Sheets: Bản sao của TĂNG CA KHO (gid=514599121)",
                    tc_cols,
                    tang_ca_rows,
                    now_iso,
                )

            if cham_cong_rows:
                cc_cols = [
                    ("ngay", "TEXT"),
                    ("ma_nv", "TEXT"),
                    ("ho_ten", "TEXT"),
                    ("bo_phan", "TEXT"),
                    ("vi_tri", "TEXT"),
                    ("cap_bac", "TEXT"),
                    ("trang_thai_cv", "TEXT"),
                    ("nhom_cham_cong", "TEXT"),
                    ("check_in", "TEXT"),
                    ("vao_sang", "TEXT"),
                    ("ra_trua", "TEXT"),
                    ("vao_chieu", "TEXT"),
                    ("ra_chieu", "TEXT"),
                    ("check_out", "TEXT"),
                    ("so_luot_goc", "INTEGER"),
                    ("so_luot_hop_le", "INTEGER"),
                    ("cac_luot_quet", "TEXT"),
                    ("trang_thai_cham_cong", "TEXT"),
                    ("gio_tc_dk", "REAL"),
                    ("gio_tc_thuc_te", "REAL"),
                    ("chenh_lech_tc", "REAL"),
                    ("khung_tc_dk", "TEXT"),
                    ("so_phieu_tc", "TEXT"),
                    ("noi_dung_tc", "TEXT"),
                    ("trang_thai_tang_ca", "TEXT"),
                    ("nguon_file", "TEXT"),
                ]
                counts["hr_cham_cong"] = _write_table_from_dicts(
                    cur,
                    "hr_cham_cong",
                    "Chấm công Vân tay & Đối chiếu Tăng ca Phòng Kho",
                    "LAN: BẢNG CÔNG TRỰC TIẾP (tab VAN TAY)",
                    cc_cols,
                    cham_cong_rows,
                    now_iso,
                )

            kht_source_label = (
                f"LAN: {', '.join(f.name for f in kht_files)}" if kht_files else "Báo cáo Kế hoạch Tuần"
            )
            if du_an_rows:
                counts["kh_du_an"] = _write_table_from_dicts(
                    cur,
                    "kh_du_an",
                    "Danh mục Dự án Kho vận",
                    kht_source_label,
                    [("ma_da", "TEXT"), ("ten_du_an", "TEXT"), ("pham_vi", "TEXT")],
                    du_an_rows,
                    now_iso,
                )

            if quy_dinh_rows:
                counts["kh_quy_dinh_tuan"] = _write_table_from_dicts(
                    cur,
                    "kh_quy_dinh_tuan",
                    "Quy định & Hướng dẫn Báo cáo Tuần",
                    kht_source_label,
                    [("loai", "TEXT"), ("muc", "TEXT"), ("noi_dung", "TEXT")],
                    quy_dinh_rows,
                    now_iso,
                )

            if task_rows:
                kh_cols = [
                    ("tab_nhan_su", "TEXT"),
                    ("ma_nv", "TEXT"),
                    ("vi_tri", "TEXT"),
                    ("trang_thai_cv", "TEXT"),
                    ("tuan_bao_cao", "TEXT"),
                    ("ten_cong_viec", "TEXT"),
                    ("nguoi_phu_trach", "TEXT"),
                    ("nguoi_ho_tro", "TEXT"),
                    ("du_an", "TEXT"),
                    ("ngay_bat_dau", "TEXT"),
                    ("ngay_ket_thuc", "TEXT"),
                    ("so_ngay", "INTEGER"),
                    ("phu_thuoc", "TEXT"),
                    ("trang_thai", "TEXT"),
                    ("tien_do_pct", "REAL"),
                    ("trang_thai_ban_giao", "TEXT"),
                    ("con_lai_ngay", "TEXT"),
                    ("ghi_chu", "TEXT"),
                ]
                counts["kh_ke_hoach_tuan"] = _write_table_from_dicts(
                    cur,
                    "kh_ke_hoach_tuan",
                    "Kế hoạch Công việc Tuần Bộ phận Kho vận",
                    kht_source_label,
                    kh_cols,
                    task_rows,
                    now_iso,
                )

            conn.commit()
            data_engine._catalog_cache = None
            views = data_engine.ensure_semantic_views(conn)
            conn.commit()
        finally:
            conn.close()

    return {
        "ok": True,
        "synced_at": now_iso,
        "counts": counts,
        "views": views,
    }
