"""Trả lời TỨC THÌ (~0.05s) cho các câu tra cứu phổ biến bằng cách dựng bảng Markdown trực tiếp từ dữ liệu SQLite,
không cần chờ máy chủ AI. Chính xác 100% vì hiển thị nguyên dữ liệu gốc."""
from __future__ import annotations

from typing import Any

from app.text_utils import strip_accents

# Thứ tự ưu tiên cột khi hiển thị (khớp theo tiền tố/chuỗi con tên cột đã chuẩn hóa)
COLUMN_PRIORITY: tuple[str, ...] = (
    "nguon_file", "loai_ton",
    "ngay", "posting_date", "document_date",
    "ma_nv", "ho_ten", "ma_vat_tu", "material", "ma_vt",
    "dien_giai", "material_description", "ten_vat_tu", "ten_anh",
    "lo_batch", "batch", "lo",
    "sl_ton_unrestricted", "sl_ton_thuc_te", "sl_ton_blocked",
    "so_luong_ton_uu", "so_luong_ton_block", "so_luong", "k_luong_ton", "s_luong", "quantity", "qty_in_unit",
    "dvt_chinh", "don_vi_tinh_chinh", "don_vi", "dvt", "base_unit", "unit_of_entry",
    "khu_vuc_ke", "ke_so_o", "tang", "vi_tri",
    "ten_du_an", "project_name", "du_an",
    "document_header_text", "duong_dan",
    "vi_tri_cong_viec", "chuc_danh", "trang_thai_lao_dong", "ngay_bat_dau_lam_viec",
)
QTY_HINTS = ("so_luong", "quantity", "qty", "k_luong", "s_luong", "sl_", "tong_")
MAX_COLS = 7
MAX_ROWS = 15

REASONING_HINTS = (
    "tai sao", "vi sao", "phan tich", "nhan xet", "danh gia", "de xuat", "goi y", "tu van",
    "giai thich", "so sanh", "du bao", "nen ", "co nen", "quy trinh", "sop", "huong dan", "cach ",
)


def needs_reasoning(norm_question: str) -> bool:
    return any(k in norm_question for k in REASONING_HINTS)


def _fmt_num(v: Any) -> str:
    try:
        f = float(v)
    except (TypeError, ValueError):
        return str(v)
    if f.is_integer():
        return f"{int(f):,}".replace(",", ".")
    s = f"{f:,.2f}".replace(",", "_").replace(".", ",").replace("_", ".")
    return s.rstrip("0").rstrip(",")


def _cell(col: str, v: Any) -> str:
    if v is None:
        return ""
    s = str(v)
    if s.startswith("http://") or s.startswith("https://"):
        return f"[Mở file ↗]({s})"
    if any(h in col for h in QTY_HINTS) and isinstance(v, (int, float)):
        return _fmt_num(v)
    if col.startswith("ngay") or col.endswith("_date"):
        s = s.replace("T00:00:00", "")
    return s.replace("|", "/").replace("\n", " ")[:60]


def _pick_columns(rows: list[dict[str, Any]]) -> list[str]:
    present = []
    for r in rows:
        for k, v in r.items():
            if v not in (None, "") and k not in present:
                present.append(k)
    chosen: list[str] = []
    for pat in COLUMN_PRIORITY:
        for c in present:
            if c not in chosen and (c == pat or c.startswith(pat)):
                chosen.append(c)
                break
        if len(chosen) >= MAX_COLS:
            break
    if len(chosen) < 3:
        for c in present:
            if c not in chosen:
                chosen.append(c)
            if len(chosen) >= MAX_COLS:
                break
    return chosen


def _table(rows: list[dict[str, Any]], labels: dict[str, str]) -> str:
    rows = rows[:MAX_ROWS]
    cols = _pick_columns(rows)
    if not cols:
        return ""
    head = "| " + " | ".join(labels.get(c, c) for c in cols) + " |"
    sep = "|" + "|".join("---" for _ in cols) + "|"
    body = ["| " + " | ".join(_cell(c, r.get(c)) for c in cols) + " |" for r in rows]
    return "\n".join([head, sep, *body])


def _short_label(original: str) -> str:
    # 'Mã vật tư (Material)' -> 'Mã vật tư' ; giữ nhãn gọn cho bảng chat
    s = original.split(" (")[0].strip()
    return s[:28] or original[:28]


def build_label_map(catalog: list[dict[str, Any]]) -> dict[str, dict[str, str]]:
    return {
        t["table_name"]: {c["name"]: _short_label(c.get("original_name") or c["name"]) for c in t["columns"]}
        for t in catalog
    }


def _render_matches(res: dict[str, Any], label_map: dict[str, dict[str, str]], icon: str) -> str | None:
    groups = res.get("matches_by_sheet")
    if groups is None:
        return None
    if not groups:
        return ""
    parts: list[str] = []
    for g in groups[:4]:
        rows = g.get("rows") or g.get("matched_rows") or []
        total = g.get("total_matched_in_sheet", len(rows))
        sheet = str(g.get("sheet_name", g.get("table_name", "")))
        shown = min(len(rows), MAX_ROWS)
        parts.append(
            f"#### {icon} {sheet} — **{_fmt_num(total)}** dòng khớp"
            + (f" (hiển thị {shown})" if total > shown else "")
            + "\n"
            + _table(rows, label_map.get(g.get("table_name", ""), {}))
        )
    if len(groups) > 4:
        parts.append(f"> Còn **{len(groups) - 4}** bảng khác cũng khớp — hãy ghi rõ tên kho để lọc gọn hơn.")
    return "\n\n".join(parts)


def _render_blocked(res: dict[str, Any], label_map: dict[str, dict[str, str]]) -> str | None:
    groups = res.get("blocked_inventory")
    if groups is None:
        return None
    if not groups:
        return "✅ Không có lô vật tư nào đang bị **Blocked stock** trên ZMM07."
    parts = [f"### ⚠️ Lô vật tư đang có Blocked stock > 0 ({_fmt_num(res.get('matched_count', 0))} lô)"]
    for g in groups:
        parts.append(f"#### {g['sheet_name']}\n" + _table(g["blocked_rows"], label_map.get(g["table_name"], {})))
    return "\n\n".join(parts)


def _render_staff(res: dict[str, Any]) -> str | None:
    if "staff" not in res:
        return None
    staff = res.get("staff") or []
    head = (
        f"### 👷 Nhân sự PHÒNG KHO: **{res.get('total_hr_records', len(staff))}** người "
        f"(**{res.get('active_working_count', '?')}** đang làm việc · {res.get('resigned_count', 0)} nghỉ việc)"
    )
    labels = {
        "ma_nv": "Mã NV", "ho_ten": "Họ tên", "vi_tri_cong_viec": "Vị trí", "chuc_danh": "Chức danh",
        "trang_thai_lao_dong": "Trạng thái", "ngay_bat_dau_lam_viec": "Ngày vào làm",
    }
    rows = [{k: r.get(k) for k in labels} for r in staff]
    if not rows:
        return head
    cols = list(labels)
    tbl = ["| " + " | ".join(labels[c] for c in cols) + " |", "|" + "|".join("---" for _ in cols) + "|"]
    for r in rows[:40]:
        tbl.append("| " + " | ".join(_cell(c, r.get(c)) for c in cols) + " |")
    return head + f"\n\n_Danh sách ({len(rows)} người khớp điều kiện):_\n" + "\n".join(tbl)


def _render_tx_summary(res: dict[str, Any]) -> str | None:
    if "theo_kho" not in res:
        return None
    per = res.get("theo_kho") or []
    period = ""
    if res.get("thang"):
        period = f" tháng {res['thang']}/{res.get('nam') or ''}".rstrip("/")
    elif res.get("nam"):
        period = f" năm {res['nam']}"
    if not per:
        return ""
    parts = [f"### 🧾 Tổng hợp nhập / xuất `{res['vat_tu_tim']}`{period}"]
    tbl = ["| Kho | Tổng nhập | Tổng xuất | Số lần nhập | Số lần xuất | ĐVT |", "|---|---:|---:|---:|---:|---|"]
    for k in per:
        tbl.append(
            f"| {k['kho']} | **{_fmt_num(k['tong_nhap'])}** | **{_fmt_num(k['tong_xuat'])}** | "
            f"{k['so_dong_nhap']} | {k['so_dong_xuat']} | {k['don_vi']} |"
        )
    parts.append("\n".join(tbl))
    for k in per:
        names = ", ".join(f"`{m['ma_vt']}` {m['ten']}" for m in k["vat_tu"][:3])
        if names:
            parts.append(f"- **{k['kho']}**: {names}")
    first = per[0]["giao_dich_gan_nhat"]
    labels = {"ngay": "Ngày", "loai": "Loại", "so_luong": "Số lượng", "don_vi": "ĐVT", "ma_vt": "Mã VT", "dien_giai": "Diễn giải"}
    parts.append(f"#### Giao dịch gần nhất ({per[0]['kho']})\n" + _table(first, labels))
    parts.append(f"> Quy ước: {res.get('quy_uoc', '')}")
    return "\n\n".join(parts)


def _render_overview(res: dict[str, Any]) -> str | None:
    if "total_sheets" not in res:
        return None
    mat = res.get("materials") or {}
    slp = res.get("slips") or {}
    stf = res.get("staff") or {}
    lines = [
        "### 📊 Tổng quan dữ liệu Phòng Kho",
        f"- **Nguồn đang kết nối:** {res.get('google_sheets_connected', 0)} Google Sheets · {res.get('total_sheets', 0)} bảng · {_fmt_num(res.get('total_rows_all_sheets', 0))} dòng",
        f"- **Tồn kho:** {_fmt_num(mat.get('total_sku', 0))} dòng tồn · ⚠️ {_fmt_num(mat.get('low_stock_count', 0))} lô Blocked",
        f"- **Giao dịch nhập/xuất:** {_fmt_num(slp.get('total_slips', 0))} dòng · {_fmt_num(slp.get('pending_count', 0))} dòng kế hoạch giao hàng",
        f"- **Nhân sự PHÒNG KHO:** {stf.get('active_on_shift', '?')}/{stf.get('total_staff', '?')} đang làm việc",
        f"- **Đồng bộ lúc:** {res.get('synced_at', '--')}",
    ]
    return "\n".join(lines)


def render_instant_answer(
    collected: list[tuple[str, dict[str, Any]]],
    catalog: list[dict[str, Any]],
) -> str | None:
    """Trả về Markdown dựng sẵn, hoặc None nếu có kết quả không tự dựng được / không có dữ liệu khớp (để AI xử lý)."""
    if not collected:
        return None
    label_map = build_label_map(catalog)
    icons = {
        "search_materials": "📦",
        "query_slips": "🧾",
        "get_slip_details": "🔍",
        "search_images_and_pdfs": "🖼️",
    }
    sections: list[str] = []
    for tool, res in collected:
        if not isinstance(res, dict):
            return None
        if tool == "search_staff":
            md = _render_staff(res)
        elif tool == "summarize_transactions":
            md = _render_tx_summary(res)
        elif tool == "get_warehouse_overview":
            md = _render_overview(res)
        elif tool in icons:
            md = _render_blocked(res, label_map)
            if md is None:
                md = _render_matches(res, label_map, icons[tool])
        else:
            return None  # SOP, SAP, SQL... -> để AI diễn giải
        if not md:
            return None  # không khớp dữ liệu -> để AI thử cách tìm khác
        sections.append(md)
    return "\n\n".join(sections)


def normalize_question(q: str) -> str:
    return strip_accents(q)
