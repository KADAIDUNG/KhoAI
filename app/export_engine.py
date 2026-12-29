"""1-Click Professional Excel Report Exporter cho KhoAI v2.0.0.

Chuyển đổi toàn bộ bảng Markdown (hoặc nội dung văn bản báo cáo) trong câu trả lời của KhoAI
thành file `.xlsx` định dạng chuyên nghiệp (header xanh đậm #1E3A8A, zebra rows #F8FAFC,
tự nhận diện số liệu, tự co giãn độ rộng cột, đóng băng hàng tiêu đề).
"""
from __future__ import annotations

import io
import re
from typing import Any

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from app.text_utils import strip_accents

# Styling palette
HEADER_FILL = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
HEADER_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
ZEBRA_FILL = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
WHITE_FILL = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
DATA_FONT = Font(name="Calibri", size=10, color="0F172A")
THIN_SIDE = Side(style="thin", color="CBD5E1")
CELL_BORDER = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)

RE_SEP_ROW = re.compile(r"^\s*\|?(?:\s*:?-{2,}:?\s*\|)+\s*:?-{2,}:?\s*\|?\s*$")
RE_HEADING = re.compile(r"^\s{0,3}#{1,6}\s+(.+?)\s*$")
RE_MD_LINK = re.compile(r"\[([^\]]+)\]\(([^)]+)\)")
RE_MD_BOLD = re.compile(r"\*\*(.+?)\*\*|__(.+?)__")
RE_MD_ITALIC = re.compile(r"(?<!\*)\*(?!\*)(.+?)(?<!\*)\*(?!\*)")
RE_MD_CODE = re.compile(r"`([^`]+)`")
RE_FORBIDDEN_SHEET = re.compile(r"[\[\]:*?/\\]")
RE_ILLEGAL_XML = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")

# Column name hints that should stay as TEXT (IDs, material codes, batches, PR/PO/WBS, PKL codes, dates, phone numbers, clock timestamps)
RE_TEXT_COL_HINT = re.compile(
    r"(?:^|[\s_/(-])("
    r"ma|ma vt|ma vat tu|ma hang|ma lo|ma pr|ma cong trinh|ma ct|ma cau kien|ma ck|material|sku|code|msnv|"
    r"lo|so lo|lo hang|batch|"
    r"wbs|po|so po|pr|so pr|so phieu|so ib|chung tu|mvt|lenh xuat|so lenh|quy cach|so xe|"
    r"ngay|date|sdt|dien thoai|phone|gio vao|gio ra|gio quet|thoi gian"
    r")(?:$|[\s_/):-])",
    re.IGNORECASE,
)
RE_QTY_COL_OVERRIDE = re.compile(
    r"(?:^|[\s_/(-])("
    r"sl|so luong|tong|ton|blocked|kha dung|chenh lech|gia|thanh tien|"
    r"kl|khoi luong|kl rieng|can xuat|thuc te|con lai|xuat vuot|tien do|ty le"
    r")(?:$|[\s_/):-])",
    re.IGNORECASE,
)


def _clean_cell_markdown(raw: str) -> str:
    s = RE_ILLEGAL_XML.sub("", str(raw or "")).strip()
    s = RE_MD_LINK.sub(r"\1", s)
    s = RE_MD_BOLD.sub(lambda m: m.group(1) or m.group(2) or "", s)
    s = RE_MD_ITALIC.sub(r"\1", s)
    s = RE_MD_CODE.sub(r"\1", s)
    return s.strip()


def _safe_excel_text(val: Any) -> Any:
    """Chống Excel Formula Injection (=, +, -, @) khi giá trị là chuỗi văn bản."""
    if isinstance(val, str) and val and val[0] in ("=", "+", "-", "@", "\t", "\r"):
        return "'" + val
    return val


def _split_pipe_row(line: str) -> list[str]:
    s = line.strip()
    if s.startswith("|"):
        s = s[1:]
    if s.endswith("|"):
        s = s[:-1]
    return [_clean_cell_markdown(c) for c in s.split("|")]


def _sanitize_sheet_name(raw_name: str, used: set[str], fallback: str) -> str:
    # Keep readable Vietnamese letters/digits/spaces while stripping emojis & Excel-forbidden chars
    s = _clean_cell_markdown(raw_name)
    s = RE_FORBIDDEN_SHEET.sub(" ", s)
    s = re.sub(r"[^\w\sÀ-ỹà-ỹĐđ\-]", " ", s)
    s = re.sub(r"\s+", " ", s).strip(" -_")
    if not s:
        s = fallback
    base = s[:31].strip() or fallback
    name = base
    idx = 2
    while name.lower() in used:
        suffix = f"_{idx}"
        name = f"{base[: 31 - len(suffix)]}{suffix}"
        idx += 1
    used.add(name.lower())
    return name


def _is_text_column(header: str) -> bool:
    h_norm = strip_accents(header).strip()
    if RE_QTY_COL_OVERRIDE.search(h_norm):
        return False
    return bool(RE_TEXT_COL_HINT.search(h_norm))


def _parse_numeric(val: str, force_text: bool = False) -> tuple[Any, str | None]:
    """Tự nhận diện giá trị số (hỗ trợ cả định dạng VN 45.216 / 12,5 lẫn chuẩn US 12.5)."""
    s = val.strip()
    if not s or force_text:
        return s, None
    # Preserve leading-zero codes/phones (e.g. '0912...', '000123') and 12+ digit IDs (avoid Excel scientific notation)
    if re.match(r"^0\d+$", s) or re.match(r"^\d{12,}$", s):
        return s, None
    # Preserve percentages as float with 0.0% format
    if s.endswith("%"):
        inner = s[:-1].strip().replace(",", ".")
        try:
            return float(inner) / 100.0, "0.0%"
        except ValueError:
            return s, None
    # Reject anything containing letters, slashes, colons, spaces
    if not re.match(r"^-?[\d.,]+$", s):
        return s, None

    # Vietnamese thousand-dot format: e.g. 45.216 or 1.234.567 or 1.234,56
    if "." in s and "," in s:
        if s.rfind(",") > s.rfind("."):
            # 1.234,56 -> 1234.56
            num_str = s.replace(".", "").replace(",", ".")
        else:
            # 1,234.56 -> 1234.56
            num_str = s.replace(",", "")
    elif "." in s:
        parts = s.lstrip("-").split(".")
        # 1.234 or 1.234.567 (all groups after first have exact 3 digits) -> thousand separator
        if len(parts) >= 2 and all(len(p) == 3 for p in parts[1:]) and 1 <= len(parts[0]) <= 3:
            num_str = s.replace(".", "")
        elif len(parts) == 2:
            num_str = s
        else:
            return s, None
    elif "," in s:
        parts = s.lstrip("-").split(",")
        if len(parts) >= 2 and all(len(p) == 3 for p in parts[1:]) and 1 <= len(parts[0]) <= 3:
            num_str = s.replace(",", "")
        elif len(parts) == 2:
            num_str = s.replace(",", ".")
        else:
            return s, None
    else:
        num_str = s

    try:
        f = float(num_str)
    except ValueError:
        return s, None
    if f.is_integer():
        return int(f), "#,##0"
    return f, "#,##0.##"


def extract_markdown_tables(markdown_text: str) -> list[tuple[str, list[str], list[list[str]]]]:
    """Trích xuất toàn bộ bảng Markdown: [(heading_title, headers, rows), ...]."""
    lines = str(markdown_text or "").splitlines()
    tables: list[tuple[str, list[str], list[list[str]]]] = []
    last_heading = ""
    in_code_fence = False
    i = 0
    n = len(lines)

    while i < n:
        line = lines[i]
        stripped = line.strip()
        if stripped.startswith("```"):
            in_code_fence = not in_code_fence
            i += 1
            continue
        if in_code_fence:
            i += 1
            continue

        hm = RE_HEADING.match(line)
        if hm:
            last_heading = hm.group(1).strip()
            i += 1
            continue

        # Detect header row followed by separator row
        if "|" in line and i + 1 < n and RE_SEP_ROW.match(lines[i + 1]):
            headers = _split_pipe_row(line)
            i += 2
            rows: list[list[str]] = []
            while i < n:
                rline = lines[i].strip()
                if not rline or "|" not in rline or rline.startswith("```") or RE_HEADING.match(lines[i]):
                    break
                if RE_SEP_ROW.match(rline):
                    i += 1
                    continue
                row_vals = _split_pipe_row(lines[i])
                # Pad or trim to match header count
                if len(row_vals) < len(headers):
                    row_vals.extend([""] * (len(headers) - len(row_vals)))
                elif len(row_vals) > len(headers):
                    row_vals = row_vals[: len(headers)]
                rows.append(row_vals)
                i += 1
            if headers and any(h for h in headers):
                tables.append((last_heading, headers, rows))
                last_heading = ""
            continue
        i += 1

    return tables


def _style_table_sheet(ws: Any, headers: list[str], rows: list[list[str]]) -> None:
    text_flags = [_is_text_column(h) for h in headers]
    col_widths = [max(10, len(h) + 4) for h in headers]

    # Row 1: Styled Header
    ws.row_dimensions[1].height = 26
    for c_idx, h in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=c_idx, value=_safe_excel_text(h))
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = CELL_BORDER

    # Row 2+: Styled Data Rows with zebra striping & numeric detection
    for r_offset, row_vals in enumerate(rows):
        r_num = r_offset + 2
        row_fill = ZEBRA_FILL if (r_offset % 2 == 1) else WHITE_FILL
        ws.row_dimensions[r_num].height = 20
        for c_idx, raw_val in enumerate(row_vals, start=1):
            parsed_val, num_fmt = _parse_numeric(raw_val, force_text=text_flags[c_idx - 1])
            safe_val = parsed_val if num_fmt else _safe_excel_text(parsed_val)
            cell = ws.cell(row=r_num, column=c_idx, value=safe_val)
            cell.fill = row_fill
            cell.font = DATA_FONT
            cell.border = CELL_BORDER
            if num_fmt:
                cell.number_format = num_fmt
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            disp_len = len(str(raw_val)) + 4
            if disp_len > col_widths[c_idx - 1]:
                col_widths[c_idx - 1] = disp_len

    for c_idx, width in enumerate(col_widths, start=1):
        ws.column_dimensions[get_column_letter(c_idx)].width = min(48, max(10, width))

    ws.freeze_panes = "A2"
    if headers:
        last_col = get_column_letter(len(headers))
        last_row = max(1, len(rows) + 1)
        ws.auto_filter.ref = f"A1:{last_col}{last_row}"


def export_markdown_tables_to_xlsx(markdown_text: str, title: str = "Bao_Cao_KhoAI") -> bytes:
    """Chuyển đổi toàn bộ bảng Markdown trong `markdown_text` sang bytes file `.xlsx` chuyên nghiệp."""
    wb = Workbook()
    tables = extract_markdown_tables(markdown_text)
    used_names: set[str] = set()

    if tables:
        for idx, (heading, headers, rows) in enumerate(tables, start=1):
            sheet_name = _sanitize_sheet_name(heading, used_names, fallback=f"Bang_{idx}")
            ws = wb.active if idx == 1 else wb.create_sheet(title=sheet_name)
            ws.title = sheet_name
            _style_table_sheet(ws, headers, rows)
    else:
        # Fallback: export clean text report lines into a formatted sheet so it never fails
        sheet_name = _sanitize_sheet_name(title, used_names, fallback="Bao_Cao")
        ws = wb.active
        ws.title = sheet_name
        clean_lines: list[list[str]] = []
        in_code = False
        for line in str(markdown_text or "").splitlines():
            s = line.strip()
            if s.startswith("```"):
                in_code = not in_code
                continue
            if in_code or not s:
                continue
            clean_lines.append([_clean_cell_markdown(s.lstrip("#>-* "))])
        if not clean_lines:
            clean_lines = [["(Không có dữ liệu)"]]
        _style_table_sheet(ws, [title or "Nội dung báo cáo"], clean_lines)
        ws.column_dimensions["A"].width = 48

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
