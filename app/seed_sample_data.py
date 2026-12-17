from __future__ import annotations

from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

from app.config import EXCEL_DIR, GOOGLE_SHEETS_CONFIG_PATH, GSHEETS_DIR, SOP_DIR, ensure_directories

SAMPLE_EXCEL_NAME = "du_lieu_kho_mau.xlsx"


def _style_header(ws) -> None:
    header_fill = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, size=11)
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.freeze_panes = "A2"


def _autofit(ws) -> None:
    for col in ws.columns:
        max_len = 0
        col_letter = col[0].column_letter
        for cell in col:
            val_len = len(str(cell.value or ""))
            if val_len > max_len:
                max_len = val_len
        ws.column_dimensions[col_letter].width = min(max(max_len + 4, 12), 42)


def generate_sample_excel(target_path: Path | None = None, force: bool = False) -> Path:
    ensure_directories()
    out_path = target_path or (EXCEL_DIR / SAMPLE_EXCEL_NAME)
    if out_path.exists() and not force:
        return out_path

    wb = Workbook()

    # 1. Sheet Vat_Tu
    ws_vt = wb.active
    ws_vt.title = "Vat_Tu"
    ws_vt.append([
        "Ma_VT", "Ten_VT", "Nhom_VT", "Don_Vi", "Ton_Hien_Tai", "Ton_Toi_Thieu",
        "Ton_Toi_Da", "Vi_Tri_Ke", "Khu_Vuc", "Don_Gia_VND", "Lo_Hang",
        "Han_Su_Dung", "Nha_Cung_Cap", "Trang_Thai",
    ])
    vat_tu_rows = [
        ("VT-CK-001", "Bu lông inox 304 M12x50", "Vật tư cơ khí", "Bộ", 420, 200, 1500, "A1-01", "Khu A - Cơ khí", 8500, "LOT-2610-A1", "Không giới hạn", "Công ty Cơ khí Kim Tín", "Đủ tồn"),
        ("VT-CK-002", "Đai ốc khóa chống xoay M12", "Vật tư cơ khí", "Cái", 130, 300, 2000, "A1-02", "Khu A - Cơ khí", 3200, "LOT-2609-A2", "Không giới hạn", "Công ty Cơ khí Kim Tín", "Sắp hết hàng"),
        ("VT-CK-003", "Que hàn điện Kim Tín KT-421 3.2mm", "Vật tư hàn", "Kg", 65, 150, 800, "A2-01", "Khu A - Cơ khí", 42000, "LOT-2611-H1", "2028-11-30", "Công ty Cơ khí Kim Tín", "Cần nhập gấp"),
        ("VT-CK-004", "Dây hàn CO2 bọc đồng ER70S-6 1.2mm", "Vật tư hàn", "Cuộn", 48, 30, 120, "A2-03", "Khu A - Cơ khí", 580000, "LOT-2611-H2", "2028-10-15", "Công ty Cơ khí Kim Tín", "Đủ tồn"),
        ("VT-CK-005", "Đá cắt sắt Hải Dương 350x3x25.4mm", "Vật tư tiêu hao", "Viên", 210, 100, 600, "A3-01", "Khu A - Cơ khí", 28000, "LOT-2610-D1", "2028-06-01", "Vật tư Công nghiệp Minh Phát", "Đủ tồn"),
        ("VT-CK-006", "Vòng bi cầu SKF 6205-2Z", "Phụ tùng máy", "Cái", 14, 25, 100, "A4-02", "Khu A - Cơ khí", 165000, "LOT-2608-S1", "Không giới hạn", "Vật tư Công nghiệp Minh Phát", "Sắp hết hàng"),
        ("VT-HC-001", "Sơn chống rỉ Epoxy Jotun Penguard Primer 20L", "Hóa chất & Sơn", "Thùng", 18, 25, 90, "B1-01", "Khu B - Hóa chất & Sơn", 2450000, "LOT-2606-J1", "2027-01-10", "Sơn Công nghiệp Jotun VN", "Sắp hết & Cận date"),
        ("VT-HC-002", "Sơn phủ Polyurethane Jotun Hardtop XP 20L", "Hóa chất & Sơn", "Thùng", 36, 20, 80, "B1-02", "Khu B - Hóa chất & Sơn", 3150000, "LOT-2609-J2", "2027-09-20", "Sơn Công nghiệp Jotun VN", "Đủ tồn"),
        ("VT-HC-003", "Dung môi pha sơn Jotun Thinner No. 17 (20L)", "Hóa chất & Sơn", "Thùng", 12, 20, 70, "B1-04", "Khu B - Hóa chất & Sơn", 1180000, "LOT-2610-J3", "2027-10-15", "Sơn Công nghiệp Jotun VN", "Sắp hết hàng"),
        ("VT-HC-004", "Dầu thủy lực Castrol Hyspin AWS 68 (Phuy 209L)", "Dầu mỡ nhờn", "Phuy", 9, 6, 24, "B2-01", "Khu B - Hóa chất & Sơn", 11500000, "LOT-2607-C1", "2028-07-01", "Dầu nhờn Đông Á", "Đủ tồn"),
        ("VT-HC-005", "Mỡ chịu nhiệt SKF LGMT 3/5 (Hộp 5Kg)", "Dầu mỡ nhờn", "Hộp", 7, 10, 40, "B2-03", "Khu B - Hóa chất & Sơn", 1420000, "LOT-2605-C2", "2027-01-05", "Dầu nhờn Đông Á", "Sắp hết & Cận date"),
        ("VT-HC-006", "Keo khóa ren Loctite 243 50ml", "Hóa chất bảo trì", "Chai", 44, 20, 100, "B3-01", "Khu B - Hóa chất & Sơn", 390000, "LOT-2608-L1", "2027-08-30", "Vật tư Công nghiệp Minh Phát", "Đủ tồn"),
        ("VT-TB-001", "Dây cáp điện Cadivi CVV 3x2.5mm2 (Cuộn 100m)", "Thiết bị điện", "Cuộn", 28, 15, 60, "C1-01", "Khu C - Điện & Thiết bị", 2850000, "LOT-2610-E1", "Không giới hạn", "Thiết bị điện Thái Sơn", "Đủ tồn"),
        ("VT-TB-002", "Aptomat MCCB Schneider 3P 100A", "Thiết bị điện", "Cái", 8, 12, 50, "C1-03", "Khu C - Điện & Thiết bị", 1350000, "LOT-2609-E2", "Không giới hạn", "Thiết bị điện Thái Sơn", "Sắp hết hàng"),
        ("VT-TB-003", "Đèn pha LED nhà xưởng Highbay 150W IP65", "Thiết bị điện", "Bộ", 22, 10, 60, "C2-01", "Khu C - Điện & Thiết bị", 890000, "LOT-2611-E3", "Không giới hạn", "Thiết bị điện Thái Sơn", "Đủ tồn"),
        ("VT-TB-004", "Cảm biến tiệm cận Omron E2E-X5ME1", "Tự động hóa", "Cái", 19, 10, 50, "C2-04", "Khu C - Điện & Thiết bị", 620000, "LOT-2610-E4", "Không giới hạn", "Thiết bị điện Thái Sơn", "Đủ tồn"),
        ("VT-BH-001", "Găng tay bảo hộ chống cắt cấp độ 5 3M", "Bảo hộ lao động", "Đôi", 85, 120, 500, "D1-01", "Khu D - Bảo hộ & Đóng gói", 95000, "LOT-2611-P1", "2029-11-01", "Bảo hộ An Toàn Việt", "Sắp hết hàng"),
        ("VT-BH-002", "Giày bảo hộ mũi thép Safety Jogger Bestrun", "Bảo hộ lao động", "Đôi", 46, 30, 150, "D1-03", "Khu D - Bảo hộ & Đóng gói", 460000, "LOT-2610-P2", "Không giới hạn", "Bảo hộ An Toàn Việt", "Đủ tồn"),
        ("VT-BH-003", "Mặt nạ phòng độc 2 phin lọc 3M 6200", "Bảo hộ lao động", "Bộ", 32, 20, 80, "D1-04", "Khu D - Bảo hộ & Đóng gói", 540000, "LOT-2609-P3", "2029-09-01", "Bảo hộ An Toàn Việt", "Đủ tồn"),
        ("VT-BH-004", "Phin lọc hơi hữu cơ 3M 6001", "Bảo hộ lao động", "Cặp", 15, 40, 200, "D1-05", "Khu D - Bảo hộ & Đóng gói", 185000, "LOT-2604-P4", "2027-01-12", "Bảo hộ An Toàn Việt", "Cần nhập gấp"),
        ("VT-DG-001", "Màng PE quấn pallet 50cm x 3.2kg", "Vật tư đóng gói", "Cuộn", 110, 50, 300, "D2-01", "Khu D - Bảo hộ & Đóng gói", 145000, "LOT-2611-G1", "Không giới hạn", "Bao bì Tân Tiến", "Đủ tồn"),
        ("VT-DG-002", "Dây đai nhựa PP đóng thùng 15mm (Cuộn 10kg)", "Vật tư đóng gói", "Cuộn", 38, 20, 100, "D2-02", "Khu D - Bảo hộ & Đóng gói", 260000, "LOT-2611-G2", "Không giới hạn", "Bao bì Tân Tiến", "Đủ tồn"),
        ("VT-DG-003", "Pallet nhựa tải trọng tĩnh 4000kg 1200x1000", "Thiết bị kho", "Cái", 64, 40, 150, "D3-01", "Khu D - Bảo hộ & Đóng gói", 680000, "LOT-2608-G3", "Không giới hạn", "Bao bì Tân Tiến", "Đủ tồn"),
        ("VT-DG-004", "Tem nhãn mã vạch nhiệt 100x150mm (Cuộn 500 tem)", "Vật tư đóng gói", "Cuộn", 11, 25, 120, "D2-04", "Khu D - Bảo hộ & Đóng gói", 78000, "LOT-2610-G4", "2027-12-31", "Bao bì Tân Tiến", "Sắp hết hàng"),
    ]
    for r in vat_tu_rows:
        ws_vt.append(list(r))
    _style_header(ws_vt)
    _autofit(ws_vt)

    # 2. Sheet Phieu_Kho
    ws_pk = wb.create_sheet("Phieu_Kho")
    ws_pk.append([
        "Ma_Phieu", "Loai_Phieu", "Ngay_Lap", "Gio_Lap", "Ma_NV_Lap",
        "Nguoi_Lap", "Nguoi_Duyet", "Doi_Tac_Bo_Phan", "Khu_Vuc_Kho",
        "Tong_So_Mat_Hang", "Tong_Gia_Tri_VND", "Trang_Thai", "Ghi_Chu",
    ])
    phieu_rows = [
        ("PNK-2026-001", "Nhập kho", "2026-12-02", "08:30", "NV-KHO-02", "Trần Minh Hùng", "Nguyễn Văn Thành", "Công ty Cơ khí Kim Tín", "Khu A - Cơ khí", 3, 33570000, "Hoàn thành", "Nhập lô que hàn & bu lông đợt 1 tháng 12"),
        ("PNK-2026-002", "Nhập kho", "2026-12-05", "09:45", "NV-KHO-03", "Lê Thị Bích Ngọc", "Nguyễn Văn Thành", "Sơn Công nghiệp Jotun VN", "Khu B - Hóa chất & Sơn", 2, 112500000, "Hoàn thành", "Đã kiểm COA và hạn sử dụng đầy đủ"),
        ("PXK-2026-001", "Xuất kho", "2026-12-06", "10:15", "NV-KHO-05", "Phạm Quốc Bảo", "Trần Minh Hùng", "Xưởng Kết Cấu Thép Số 1", "Khu A - Cơ khí", 3, 18900000, "Hoàn thành", "Xuất vật tư hàn cho dự án Bồn chứa B04"),
        ("PXK-2026-002", "Xuất kho", "2026-12-08", "14:10", "NV-KHO-03", "Lê Thị Bích Ngọc", "Nguyễn Văn Thành", "Đội Sơn Chống Ăn Mòn", "Khu B - Hóa chất & Sơn", 2, 41360000, "Hoàn thành", "Xuất theo nguyên tắc FEFO lô LOT-2606-J1"),
        ("PNK-2026-003", "Nhập kho", "2026-12-09", "11:00", "NV-KHO-04", "Võ Hoàng Nam", "Nguyễn Văn Thành", "Thiết bị điện Thái Sơn", "Khu C - Điện & Thiết bị", 3, 66700000, "Hoàn thành", "Nhập cáp điện Cadivi và đèn nhà xưởng"),
        ("PDC-2026-001", "Điều chuyển", "2026-12-10", "15:20", "NV-KHO-07", "Đặng Quốc Tuấn", "Trần Minh Hùng", "Kho Phụ Trợ Xưởng 2", "Khu D - Bảo hộ & Đóng gói", 2, 17400000, "Hoàn thành", "Điều chuyển pallet nhựa và màng PE sang Xưởng 2"),
        ("PXK-2026-003", "Xuất kho", "2026-12-11", "08:50", "NV-KHO-06", "Hoàng Thị Mai", "Trần Minh Hùng", "Tổ Bảo Trì Cơ Điện", "Khu C - Điện & Thiết bị", 3, 21130000, "Hoàn thành", "Phục vụ bảo trì định kỳ cẩu trục 20 tấn"),
        ("PKK-2026-001", "Kiểm kê", "2026-12-12", "16:00", "NV-KHO-09", "Bùi Thanh Thảo", "Nguyễn Văn Thành", "Nội bộ Kho Khu A", "Khu A - Cơ khí", 3, 0, "Hoàn thành", "Kiểm kê tuần hoàn Khu A: thiếu 5 cái đai ốc M12"),
        ("PNK-2026-004", "Nhập kho", "2026-12-13", "09:10", "NV-KHO-08", "Ngô Văn Phúc", "Nguyễn Văn Thành", "Bảo hộ An Toàn Việt", "Khu D - Bảo hộ & Đóng gói", 2, 32400000, "Hoàn thành", "Nhập bổ sung giày bảo hộ & mặt nạ 3M"),
        ("PXK-2026-004", "Xuất kho", "2026-12-14", "13:40", "NV-KHO-05", "Phạm Quốc Bảo", "Trần Minh Hùng", "Xưởng Kết Cấu Thép Số 2", "Khu A - Cơ khí", 3, 16820000, "Hoàn thành", "Xuất que hàn, đá cắt và găng tay chống cắt"),
        ("PNK-2026-005", "Nhập kho", "2026-12-15", "10:05", "NV-KHO-03", "Lê Thị Bích Ngọc", "Nguyễn Văn Thành", "Dầu nhờn Đông Á", "Khu B - Hóa chất & Sơn", 2, 53100000, "Hoàn thành", "Nhập 4 phuy dầu thủy lực Castrol & 5 hộp mỡ SKF"),
        ("PXK-2026-005", "Xuất kho", "2026-12-15", "15:30", "NV-KHO-03", "Lê Thị Bích Ngọc", "Nguyễn Văn Thành", "Đội Sơn Chống Ăn Mòn", "Khu B - Hóa chất & Sơn", 2, 23240000, "Hoàn thành", "Xuất sơn Epoxy và dung môi pha sơn ca chiều"),
        ("PKK-2026-002", "Kiểm kê", "2026-12-15", "16:45", "NV-KHO-09", "Bùi Thanh Thảo", "Nguyễn Văn Thành", "Nội bộ Kho Khu B", "Khu B - Hóa chất & Sơn", 2, 0, "Hoàn thành", "Phát hiện 18 thùng sơn Epoxy & 7 hộp mỡ SKF sắp cận date T1/2027"),
        ("PNK-2026-006", "Nhập kho", "2026-12-16", "07:45", "NV-KHO-02", "Trần Minh Hùng", "Nguyễn Văn Thành", "Công ty Cơ khí Kim Tín", "Khu A - Cơ khí", 2, 14500000, "Đang xử lý", "Xe giao hàng đang dỡ tại cửa nhập Gate 1, chờ QC kiểm"),
        ("PXK-2026-006", "Xuất kho", "2026-12-16", "08:05", "NV-KHO-05", "Phạm Quốc Bảo", "Trần Minh Hùng", "Xưởng Lắp Ráp Thiết Bị", "Khu A - Cơ khí", 3, 12770000, "Đang xử lý", "Đang soạn hàng tại kệ A1 & C1"),
        ("PXK-2026-007", "Xuất kho", "2026-12-16", "08:15", "NV-KHO-06", "Hoàng Thị Mai", "Chờ duyệt", "Đội An Toàn HSE", "Khu D - Bảo hộ & Đóng gói", 2, 6550000, "Chờ duyệt", "Cấp phát phin lọc 3M & găng tay cho nhân sự mới"),
        ("PDC-2026-002", "Điều chuyển", "2026-12-16", "08:20", "NV-KHO-07", "Đặng Quốc Tuấn", "Chờ duyệt", "Kho Lạnh Hoá Chất Phụ", "Khu B - Hóa chất & Sơn", 1, 9960000, "Chờ duyệt", "Chuyển 6 hộp mỡ chịu nhiệt SKF sang khu mát B2-Sub"),
        ("PNK-2026-007", "Nhập kho", "2026-12-16", "08:22", "NV-KHO-04", "Võ Hoàng Nam", "Chờ duyệt", "Vật tư Công nghiệp Minh Phát", "Khu A - Cơ khí", 2, 8700000, "Tạm hoãn", "Tạm hoãn nhập do thiếu biên bản CO/CQ vòng bi SKF"),
    ]
    for r in phieu_rows:
        ws_pk.append(list(r))
    _style_header(ws_pk)
    _autofit(ws_pk)

    # 3. Sheet Chi_Tiet_Phieu
    ws_ct = wb.create_sheet("Chi_Tiet_Phieu")
    ws_ct.append([
        "Ma_CT", "Ma_Phieu", "Ma_VT", "Ten_VT", "Don_Vi",
        "SL_Yeu_Cau", "SL_Thuc_Te", "Chenh_Lech", "Vi_Tri_Ke",
        "Lo_Hang", "Tinh_Trang_Hang", "Ghi_Chu_Dong",
    ])
    chi_tiet_rows = [
        ("CT-001", "PNK-2026-001", "VT-CK-001", "Bu lông inox 304 M12x50", "Bộ", 500, 500, 0, "A1-01", "LOT-2610-A1", "Đạt chuẩn", "Đủ số lượng"),
        ("CT-002", "PNK-2026-001", "VT-CK-003", "Que hàn điện Kim Tín KT-421 3.2mm", "Kg", 200, 200, 0, "A2-01", "LOT-2611-H1", "Đạt chuẩn", "Bao bì khô ráo"),
        ("CT-003", "PNK-2026-001", "VT-CK-004", "Dây hàn CO2 bọc đồng ER70S-6 1.2mm", "Cuộn", 36, 36, 0, "A2-03", "LOT-2611-H2", "Đạt chuẩn", "Đạt QC"),
        ("CT-004", "PNK-2026-002", "VT-HC-001", "Sơn chống rỉ Epoxy Jotun Penguard Primer 20L", "Thùng", 20, 20, 0, "B1-01", "LOT-2606-J1", "Đạt chuẩn", "Lưu ý xuất trước T1/2027"),
        ("CT-005", "PNK-2026-002", "VT-HC-002", "Sơn phủ Polyurethane Jotun Hardtop XP 20L", "Thùng", 20, 20, 0, "B1-02", "LOT-2609-J2", "Đạt chuẩn", "Đủ thành phần A+B"),
        ("CT-006", "PXK-2026-001", "VT-CK-003", "Que hàn điện Kim Tín KT-421 3.2mm", "Kg", 100, 100, 0, "A2-01", "LOT-2611-H1", "Bình thường", "Xuất cho tổ hàn 1"),
        ("CT-007", "PXK-2026-001", "VT-CK-004", "Dây hàn CO2 bọc đồng ER70S-6 1.2mm", "Cuộn", 20, 20, 0, "A2-03", "LOT-2611-H2", "Bình thường", "Xuất cho tổ hàn MIG"),
        ("CT-008", "PXK-2026-001", "VT-CK-005", "Đá cắt sắt Hải Dương 350x3x25.4mm", "Viên", 110, 110, 0, "A3-01", "LOT-2610-D1", "Bình thường", "Đã ký nhận"),
        ("CT-009", "PXK-2026-002", "VT-HC-001", "Sơn chống rỉ Epoxy Jotun Penguard Primer 20L", "Thùng", 12, 12, 0, "B1-01", "LOT-2606-J1", "Cận date", "Ưu tiên xuất FEFO"),
        ("CT-010", "PXK-2026-002", "VT-HC-003", "Dung môi pha sơn Jotun Thinner No. 17 (20L)", "Thùng", 10, 10, 0, "B1-04", "LOT-2610-J3", "Bình thường", "Xuất kèm sơn lót"),
        ("CT-011", "PNK-2026-003", "VT-TB-001", "Dây cáp điện Cadivi CVV 3x2.5mm2 (Cuộn 100m)", "Cuộn", 15, 15, 0, "C1-01", "LOT-2610-E1", "Đạt chuẩn", "Đủ tem chống giả"),
        ("CT-012", "PNK-2026-003", "VT-TB-003", "Đèn pha LED nhà xưởng Highbay 150W IP65", "Bộ", 20, 20, 0, "C2-01", "LOT-2611-E3", "Đạt chuẩn", "Đã test sáng mẫu 3 bộ"),
        ("CT-013", "PNK-2026-003", "VT-TB-004", "Cảm biến tiệm cận Omron E2E-X5ME1", "Cái", 10, 10, 0, "C2-04", "LOT-2610-E4", "Đạt chuẩn", "Hàng nguyên hộp"),
        ("CT-014", "PDC-2026-001", "VT-DG-003", "Pallet nhựa tải trọng tĩnh 4000kg 1200x1000", "Cái", 20, 20, 0, "D3-01", "LOT-2608-G3", "Bình thường", "Xe nâng số 02 vận chuyển"),
        ("CT-015", "PDC-2026-001", "VT-DG-001", "Màng PE quấn pallet 50cm x 3.2kg", "Cuộn", 26, 26, 0, "D2-01", "LOT-2611-G1", "Bình thường", "Bàn giao kho xưởng 2"),
        ("CT-016", "PXK-2026-003", "VT-TB-002", "Aptomat MCCB Schneider 3P 100A", "Cái", 6, 6, 0, "C1-03", "LOT-2609-E2", "Bình thường", "Thay tủ điện cẩu trục"),
        ("CT-017", "PXK-2026-003", "VT-CK-006", "Vòng bi cầu SKF 6205-2Z", "Cái", 12, 12, 0, "A4-02", "LOT-2608-S1", "Bình thường", "Bảo trì cụm con lăn"),
        ("CT-018", "PXK-2026-003", "VT-HC-004", "Dầu thủy lực Castrol Hyspin AWS 68 (Phuy 209L)", "Phuy", 1, 1, 0, "B2-01", "LOT-2607-C1", "Bình thường", "Thay dầu trạm nguồn"),
        ("CT-019", "PKK-2026-001", "VT-CK-001", "Bu lông inox 304 M12x50", "Bộ", 420, 420, 0, "A1-01", "LOT-2610-A1", "Khớp tồn", "Đúng sổ sách"),
        ("CT-020", "PKK-2026-001", "VT-CK-002", "Đai ốc khóa chống xoay M12", "Cái", 135, 130, -5, "A1-02", "LOT-2609-A2", "Lệch thiếu", "Rơi vãi tại khay lẻ, đã lập biên bản"),
        ("CT-021", "PKK-2026-001", "VT-CK-003", "Que hàn điện Kim Tín KT-421 3.2mm", "Kg", 65, 65, 0, "A2-01", "LOT-2611-H1", "Khớp tồn", "Cảnh báo dưới mức tối thiểu"),
        ("CT-022", "PNK-2026-004", "VT-BH-002", "Giày bảo hộ mũi thép Safety Jogger Bestrun", "Đôi", 40, 40, 0, "D1-03", "LOT-2610-P2", "Đạt chuẩn", "Size 40-43"),
        ("CT-023", "PNK-2026-004", "VT-BH-003", "Mặt nạ phòng độc 2 phin lọc 3M 6200", "Bộ", 25, 25, 0, "D1-04", "LOT-2609-P3", "Đạt chuẩn", "Nguyên tem 3M"),
        ("CT-024", "PXK-2026-004", "VT-CK-003", "Que hàn điện Kim Tín KT-421 3.2mm", "Kg", 250, 250, 0, "A2-01", "LOT-2611-H1", "Bình thường", "Xuất ca chiều cho Xưởng 2"),
        ("CT-025", "PXK-2026-004", "VT-CK-005", "Đá cắt sắt Hải Dương 350x3x25.4mm", "Viên", 120, 120, 0, "A3-01", "LOT-2610-D1", "Bình thường", "Đủ số lượng"),
        ("CT-026", "PXK-2026-004", "VT-BH-001", "Găng tay bảo hộ chống cắt cấp độ 5 3M", "Đôi", 30, 30, 0, "D1-01", "LOT-2611-P1", "Bình thường", "Cấp kèm tổ cắt mài"),
        ("CT-027", "PNK-2026-005", "VT-HC-004", "Dầu thủy lực Castrol Hyspin AWS 68 (Phuy 209L)", "Phuy", 4, 4, 0, "B2-01", "LOT-2607-C1", "Đạt chuẩn", "Phuy nguyên niêm chì"),
        ("CT-028", "PNK-2026-005", "VT-HC-005", "Mỡ chịu nhiệt SKF LGMT 3/5 (Hộp 5Kg)", "Hộp", 5, 5, 0, "B2-03", "LOT-2605-C2", "Đạt chuẩn", "Đã xếp kệ B2-03"),
        ("CT-029", "PXK-2026-005", "VT-HC-001", "Sơn chống rỉ Epoxy Jotun Penguard Primer 20L", "Thùng", 7, 7, 0, "B1-01", "LOT-2606-J1", "Cận date", "Xuất tiếp lô cận date"),
        ("CT-030", "PXK-2026-005", "VT-HC-003", "Dung môi pha sơn Jotun Thinner No. 17 (20L)", "Thùng", 5, 5, 0, "B1-04", "LOT-2610-J3", "Bình thường", "Xuất theo định mức pha"),
        ("CT-031", "PKK-2026-002", "VT-HC-001", "Sơn chống rỉ Epoxy Jotun Penguard Primer 20L", "Thùng", 18, 18, 0, "B1-01", "LOT-2606-J1", "Khớp - Cận date", "Hạn dùng 2027-01-10, đề nghị ưu tiên xuất"),
        ("CT-032", "PKK-2026-002", "VT-HC-005", "Mỡ chịu nhiệt SKF LGMT 3/5 (Hộp 5Kg)", "Hộp", 7, 7, 0, "B2-03", "LOT-2605-C2", "Khớp - Cận date", "Hạn dùng 2027-01-05"),
        ("CT-033", "PNK-2026-006", "VT-CK-003", "Que hàn điện Kim Tín KT-421 3.2mm", "Kg", 300, 0, -300, "A2-01", "LOT-2612-H5", "Đang kiểm QC", "Đang dỡ hàng tại Gate 1"),
        ("CT-034", "PNK-2026-006", "VT-CK-002", "Đai ốc khóa chống xoay M12", "Cái", 600, 0, -600, "A1-02", "LOT-2612-A8", "Đang kiểm QC", "Chờ cân đếm"),
        ("CT-035", "PXK-2026-006", "VT-CK-001", "Bu lông inox 304 M12x50", "Bộ", 80, 80, 0, "A1-01", "LOT-2610-A1", "Đã nhặt hàng", "Đang đóng khay bàn giao"),
        ("CT-036", "PXK-2026-006", "VT-TB-001", "Dây cáp điện Cadivi CVV 3x2.5mm2 (Cuộn 100m)", "Cuộn", 3, 3, 0, "C1-01", "LOT-2610-E1", "Đang nhặt hàng", "Nhân viên Bảo đang lấy tại kệ C1"),
        ("CT-037", "PXK-2026-006", "VT-HC-006", "Keo khóa ren Loctite 243 50ml", "Chai", 9, 9, 0, "B3-01", "LOT-2608-L1", "Đã nhặt hàng", "Đủ"),
        ("CT-038", "PXK-2026-007", "VT-BH-004", "Phin lọc hơi hữu cơ 3M 6001", "Cặp", 15, 0, 0, "D1-05", "LOT-2604-P4", "Chờ duyệt xuất", "Sẽ chạm mức hết tồn nếu xuất hết 15 cặp"),
        ("CT-039", "PXK-2026-007", "VT-BH-001", "Găng tay bảo hộ chống cắt cấp độ 5 3M", "Đôi", 40, 0, 0, "D1-01", "LOT-2611-P1", "Chờ duyệt xuất", "Chờ Trưởng kho duyệt"),
        ("CT-040", "PDC-2026-002", "VT-HC-005", "Mỡ chịu nhiệt SKF LGMT 3/5 (Hộp 5Kg)", "Hộp", 6, 0, 0, "B2-03", "LOT-2605-C2", "Chờ điều chuyển", "Bảo quản nhiệt độ mát < 25 độ C"),
        ("CT-041", "PNK-2026-007", "VT-CK-006", "Vòng bi cầu SKF 6205-2Z", "Cái", 40, 0, -40, "A4-02", "LOT-2612-S9", "Tạm giữ khu chờ", "Thiếu chứng nhận CO/CQ bản gốc"),
        ("CT-042", "PNK-2026-007", "VT-HC-006", "Keo khóa ren Loctite 243 50ml", "Chai", 5, 0, -5, "B3-01", "LOT-2612-L4", "Tạm giữ khu chờ", "Đi cùng đơn Minh Phát"),
    ]
    for r in chi_tiet_rows:
        ws_ct.append(list(r))
    _style_header(ws_ct)
    _autofit(ws_ct)

    # 4. Sheet Nhan_Su_Kho
    ws_ns = wb.create_sheet("Nhan_Su_Kho")
    ws_ns.append([
        "Ma_NV", "Ho_Ten", "Chuc_Vu", "Khu_Vuc_Phu_Trach", "Ca_Lam_Viec_Hom_Nay",
        "So_Dien_Thoai", "So_Noi_Bo", "Email", "Chung_Chi_Nghiep_Vu",
        "Trang_Thai_Lam_Viec", "Ghi_Chu",
    ])
    nhan_su_rows = [
        ("NV-KHO-01", "Nguyễn Văn Thành", "Trưởng bộ phận Kho", "Toàn bộ hệ thống kho (Khu A, B, C, D)", "Ca Hành chính (07:30 - 16:30)", "0903.112.456", "Ext 101", "thanh.nv@congty.vn", "Quản trị WMS, An toàn PCCC, ISO 9001", "Đang làm việc", "Phê duyệt phiếu hạn mức cao & điều chỉnh kiểm kê"),
        ("NV-KHO-02", "Trần Minh Hùng", "Thủ kho chính (Cơ khí & Kim khí)", "Khu A - Cơ khí", "Ca Sáng (06:00 - 14:00)", "0908.234.789", "Ext 102", "hung.tm@congty.vn", "Thủ kho bậc 3, An toàn thiết bị nâng", "Đang làm việc", "Phụ trách chính Gate 1 và duyệt xuất Khu A"),
        ("NV-KHO-03", "Lê Thị Bích Ngọc", "Thủ kho Hóa chất & Sơn", "Khu B - Hóa chất & Sơn", "Ca Hành chính (07:30 - 16:30)", "0912.556.321", "Ext 103", "ngoc.ltb@congty.vn", "An toàn Hóa chất nguy hiểm, PCCC chuyên trách", "Đang làm việc", "Kiểm soát MSDS, COA và lô hàng FEFO Khu B"),
        ("NV-KHO-04", "Võ Hoàng Nam", "Thủ kho Điện & Phụ tùng", "Khu C - Điện & Thiết bị", "Ca Hành chính (07:30 - 16:30)", "0937.889.104", "Ext 104", "nam.vh@congty.vn", "Bảo quản thiết bị điện tử & tự động hóa", "Đang làm việc", "Quản lý linh kiện chính xác & cáp điện"),
        ("NV-KHO-05", "Phạm Quốc Bảo", "Nhân viên Soạn hàng (Picker)", "Khu A - Cơ khí & Khu C", "Ca Sáng (06:00 - 14:00)", "0974.331.678", "Ext 105", "bao.pq@congty.vn", "Vận hành xe nâng tay điện, PDA Barcode", "Đang làm việc", "Đang thực hiện soạn phiếu PXK-2026-006"),
        ("NV-KHO-06", "Hoàng Thị Mai", "Nhân viên Giao nhận & Bảo hộ", "Khu D - Bảo hộ & Đóng gói", "Ca Sáng (06:00 - 14:00)", "0988.412.905", "Ext 106", "mai.ht@congty.vn", "Nghiệp vụ kho & cấp phát PPE", "Đang làm việc", "Phụ trách cấp phát bảo hộ lao động & vật tư đóng gói"),
        ("NV-KHO-07", "Đặng Quốc Tuấn", "Nhân viên Vận hành Xe nâng", "Toàn kho & Bãi dỡ hàng Gate 1-2", "Ca Sáng (06:00 - 14:00)", "0909.765.432", "Ext 107", "tuan.dq@congty.vn", "Chứng chỉ vận hành Xe nâng điện & dầu 3.5 tấn", "Đang làm việc", "Phụ trách xe nâng Forklift #01 và #02"),
        ("NV-KHO-08", "Ngô Văn Phúc", "Nhân viên Giao nhận Ca Chiều", "Khu A & Khu D", "Ca Chiều (14:00 - 22:00)", "0962.198.345", "Ext 108", "phuc.nv@congty.vn", "PDA Barcode, PCCC cơ sở", "Chưa vào ca", "Bắt đầu nhận ca lúc 14:00"),
        ("NV-KHO-09", "Bùi Thanh Thảo", "Chuyên viên Kiểm kê & Dữ liệu kho", "Toàn kho (Văn phòng kho)", "Ca Hành chính (07:30 - 16:30)", "0919.654.887", "Ext 109", "thao.bt@congty.vn", "Kiểm soát tồn kho, Excel/Google Sheets nâng cao", "Đang làm việc", "Đối chiếu số liệu Cycle Count hàng ngày"),
        ("NV-KHO-10", "Đỗ Minh Khôi", "Nhân viên QC Kiểm phẩm đầu vào", "Khu vực IQC - Gate 1", "Ca Sáng (06:00 - 14:00)", "0932.440.119", "Ext 110", "khoi.dm@congty.vn", "Đo lường cơ khí, Kiểm định CO/CQ/COA", "Đang làm việc", "Đang kiểm lô hàng PNK-2026-006 tại Gate 1"),
        ("NV-KHO-11", "Lý Văn Hải", "Nhân viên Vận hành Xe nâng Ca Chiều", "Toàn kho & Gate 1-2", "Ca Chiều (14:00 - 22:00)", "0945.302.771", "Ext 111", "hai.lv@congty.vn", "Chứng chỉ vận hành Xe nâng 3.5 tấn", "Chưa vào ca", "Trực xe nâng ca chiều cho xưởng sản xuất"),
        ("NV-KHO-12", "Phan Thị Kim Ngân", "Nhân viên Chứng từ & Hành chính Kho", "Văn phòng Kho Trung tâm", "Nghỉ phép năm", "0977.812.600", "Ext 112", "ngan.ptk@congty.vn", "Lưu trữ chứng từ kế toán kho", "Nghỉ phép", "Nghỉ phép ngày 16/12/2026, chị Thảo hỗ trợ thay"),
    ]
    for r in nhan_su_rows:
        ws_ns.append(list(r))
    _style_header(ws_ns)
    _autofit(ws_ns)

    # 5. Sheet Nha_Cung_Cap_Doi_Tac
    ws_dt = wb.create_sheet("Nha_Cung_Cap_Doi_Tac")
    ws_dt.append([
        "Ma_DT", "Ten_Doi_Tac", "Phan_Loai", "Nguoi_Lien_He",
        "So_Dien_Thoai", "Mat_Hang_Hoac_Nhu_Cau", "Thoi_Gian_Giao_TB", "Danh_Gia",
    ])
    doi_tac_rows = [
        ("NCC-01", "Công ty Cơ khí Kim Tín", "Nhà cung cấp", "Anh Lê Quang (Sales)", "0902.881.223", "Bu lông, đai ốc, que hàn, dây hàn CO2", "2 ngày", "A - Uy tín, đúng hẹn"),
        ("NCC-02", "Sơn Công nghiệp Jotun VN", "Nhà cung cấp", "Chị Thu Hà", "0913.774.990", "Sơn Epoxy, sơn PU, dung môi Thinner", "3 ngày", "A - Đầy đủ COA/MSDS"),
        ("NCC-03", "Thiết bị điện Thái Sơn", "Nhà cung cấp", "Anh Minh Đức", "0983.115.662", "Cáp Cadivi, MCCB Schneider, đèn LED, cảm biến", "2 ngày", "A - Hỗ trợ đổi trả nhanh"),
        ("NCC-04", "Vật tư Công nghiệp Minh Phát", "Nhà cung cấp", "Anh Hoàng Long", "0907.552.318", "Vòng bi SKF, đá cắt, keo Loctite", "1-2 ngày", "B - Đôi khi bổ sung CO/CQ chậm"),
        ("NCC-05", "Bảo hộ An Toàn Việt", "Nhà cung cấp", "Chị Mỹ Linh", "0938.900.412", "Găng tay 3M, giày Jogger, mặt nạ & phin lọc", "2 ngày", "A - Giá tốt, giao nhanh"),
        ("NCC-06", "Dầu nhờn Đông Á", "Nhà cung cấp", "Anh Trọng Nghĩa", "0918.204.555", "Dầu thủy lực Castrol, mỡ chịu nhiệt SKF", "3 ngày", "A - Hàng chính hãng"),
        ("NCC-07", "Bao bì Tân Tiến", "Nhà cung cấp", "Anh Quốc Huy", "0979.640.123", "Màng PE, dây đai PP, pallet nhựa, tem mã vạch", "1 ngày", "A - Giao trong ngày khi cần gấp"),
        ("BP-SX-01", "Xưởng Kết Cấu Thép Số 1 & 2", "Bộ phận nội bộ", "Quản đốc Trần Văn Sơn", "Ext 201", "Nhận vật tư hàn, cơ khí, đá cắt hàng ngày", "Trong ca", "Nội bộ ưu tiên 1"),
    ]
    for r in doi_tac_rows:
        ws_dt.append(list(r))
    _style_header(ws_dt)
    _autofit(ws_dt)

    wb.save(out_path)
    return out_path


def generate_sample_sops(force: bool = False) -> list[Path]:
    ensure_directories()
    sops = {
        "SOP-01_Quy_Trinh_Nhap_Kho_Va_QC.md": """# SOP-01: Quy Trình Nhập Kho Và Kiểm Tra Chất Lượng Đầu Vào (IQC)

## 1. Mục đích & Phạm vi
Áp dụng cho toàn bộ hàng hóa, vật tư cơ khí, hóa chất, thiết bị điện và bảo hộ lao động khi nhập vào Kho Trung Tâm (Gate 1 & Gate 2).

## 2. Các bước thực hiện chuẩn
1. **Tiếp nhận thông báo giao hàng (Trước 2 giờ):**
   - Thủ kho đối chiếu Đơn đặt hàng (PO) và sắp xếp vị trí bãi đỗ tại Gate 1 (hàng cơ khí/điện) hoặc Gate 2 (hóa chất/sơn).
2. **Kiểm đếm sơ bộ & Kiểm tra chứng từ:**
   - Yêu cầu nhà cung cấp xuất trình: Phiếu giao hàng, Hóa đơn/Phiếu xuất kho NCC, Chứng chỉ xuất xứ/chất lượng (**CO/CQ**) đối với phụ tùng - vòng bi - thiết bị điện, và **COA / MSDS** đối với sơn & hóa chất.
   - **Lưu ý bắt buộc:** Nếu thiếu CO/CQ hoặc COA bản chuẩn, thủ kho lập tức chuyển trạng thái phiếu sang **`Tạm hoãn`**, đưa hàng vào **Khu vực Chờ xử lý (Quarantine Zone)** và dán nhãn vàng *"HÀNG CHỜ CHỨNG TỪ"*. Không được nhập vào tồn kho khả dụng.
3. **Kiểm tra chất lượng đầu vào (IQC):**
   - Nhân viên QC kho (`Đỗ Minh Khôi` - Ext 110) kiểm tra ngoại quan, quy cách, hạn sử dụng:
     - Hàng sơn/hóa chất: Hạn sử dụng còn lại phải **>= 70% tổng vòng đời** sản phẩm. Bao bì không móp méo, rò rỉ.
     - Vật tư hàn (que hàn, dây hàn): Thùng/cuộn còn nguyên màng co chống ẩm.
4. **Dán tem Lô hàng (Barcode/Lot) & Lập Phiếu Nhập Kho (`PNK`):**
   - Mỗi kiện hàng đạt QC được dán tem gồm: `Mã VT`, `Số Lô (LOT)`, `Ngày nhập`, `Hạn sử dụng`.
   - Thủ kho lập phiếu `PNK-YYYY-XXX`, Trưởng kho (`Nguyễn Văn Thành` - Ext 101) phê duyệt hoàn tất và xếp hàng lên đúng vị trí kệ quy định.

## 3. Xử lý hàng lỗi, thiếu hụt hoặc sai quy cách
- Lập **Biên bản bất thường đầu vào** có chữ ký của Tài xế NCC + Thủ kho + Nhân viên QC trong vòng **30 phút** từ khi phát hiện.
- Chụp ảnh hiện trạng tối thiểu 3 góc, gửi Bộ phận Mua hàng yêu cầu NCC đổi trả trong vòng 48 giờ.
""",
        "SOP-02_Quy_Trinh_Xuat_Kho_FIFO_FEFO.md": """# SOP-02: Quy Trình Xuất Kho, Soạn Hàng Và Nguyên Tắc FIFO / FEFO

## 1. Nguyên tắc xuất kho bắt buộc
- **FEFO (First Expired, First Out - Hết hạn trước xuất trước):** Bắt buộc áp dụng cho toàn bộ **Khu B (Hóa chất, Sơn, Dung môi, Dầu mỡ, Keo)** và phin lọc phòng độc. Các lô hàng còn hạn dưới **45 ngày** phải được gắn cờ cảnh báo *"Cận date"* và ưu tiên xuất đầu tiên.
- **FIFO (First In, First Out - Nhập trước xuất trước):** Áp dụng cho vật tư cơ khí, thiết bị điện, bảo hộ và đóng gói tại Khu A, Khu C, Khu D.

## 2. Quy trình 5 bước xuất kho
1. **Tiếp nhận Yêu cầu vật tư:**
   - Các xưởng sản xuất / đội bảo trì gửi yêu cầu xuất vật tư có xác nhận của Quản đốc/Tổ trưởng.
2. **Kiểm tra tồn kho & Phê duyệt Phiếu Xuất Kho (`PXK`):**
   - Phiếu xuất thông thường (< 30.000.000 VNĐ): Thủ kho chính (`Trần Minh Hùng` - Ext 102 hoặc Thủ kho khu vực) duyệt.
   - Phiếu xuất giá trị cao (>= 30.000.000 VNĐ) hoặc xuất làm tồn kho chạm dưới **50% Tồn tối thiểu**: Bắt buộc **Trưởng bộ phận Kho (`Nguyễn Văn Thành` - Ext 101)** phê duyệt.
3. **Soạn hàng (Picking):**
   - Nhân viên soạn hàng kiểm tra đúng **Vị trí kệ** và **Mã Lô (`Lo_Hang`)** in trên phiếu `PXK`. Tuyệt đối không tự ý lấy lô mới ở ngoài nếu lô cũ/cận date còn trên kệ.
4. **Kiểm tra chéo & Bàn giao:**
   - Thủ kho kiểm đếm chéo cùng người nhận hàng tại quầy giao nhận, hai bên ký xác nhận số lượng thực xuất (`SL_Thuc_Te`).
5. **Cập nhật tồn kho ngay trong ca:**
   - Chuyển trạng thái phiếu sang `Hoàn thành` trên file quản lý kho trong vòng **15 phút** sau khi bàn giao.
""",
        "SOP-03_Quy_Trinh_Kiem_Ke_Va_Xu_Ly_Chenh_Lech.md": """# SOP-03: Quy Trình Kiểm Kê Kho Và Xử Lý Chênh Lệch Tồn Kho

## 1. Lịch kiểm kê định kỳ
- **Kiểm kê tuần hoàn (Cycle Count - Hàng ngày lúc 16:00):** Chuyên viên kiểm kê (`Bùi Thanh Thảo` - Ext 109) chọn ngẫu nhiên 5-10 mã vật tư thuộc nhóm giá trị cao hoặc biến động nhiều để đếm thực tế.
- **Tổng kiểm kê cuối tháng:** Thực hiện vào ngày làm việc cuối cùng của tháng. Tạm dừng xuất/nhập thông thường từ 13:30 đến 17:00 (trừ trường hợp khẩn cấp phục vụ sửa chữa sự cố sản xuất có chữ ký Giám đốc Nhà máy).

## 2. Quy trình lập Phiếu Kiểm Kê (`PKK`) và xử lý lệch tồn
1. In danh sách kiểm kê **ẩn cột số lượng sổ sách** (Blind Count) để nhân viên đếm độc lập thực tế trên kệ.
2. Đối chiếu `SL_Thuc_Te` và `SL_So_Sach`:
   - Nếu khớp (`Chenh_Lech = 0`): Ghi nhận `Khớp tồn`, kiểm tra thêm tình trạng bao bì và hạn sử dụng.
   - Nếu lệch (`Chenh_Lech != 0`): Đếm lại lần 2 cùng Thủ kho khu vực, rà soát các phiếu `PNK`, `PXK`, `PDC` đang ở trạng thái `Đang xử lý` trong ngày.
3. **Thẩm quyền phê duyệt điều chỉnh chênh lệch:**
   - Giá trị lệch < 1.000.000 VNĐ: Trưởng bộ phận Kho phê duyệt biên bản giải trình.
   - Giá trị lệch >= 1.000.000 VNĐ: Lập biên bản trình Phòng Kế toán và Giám đốc Nhà máy phê duyệt.

## 3. Cảnh báo tồn kho tối thiểu (Reorder Point)
- Khi `Ton_Hien_Tai <= Ton_Toi_Thieu`: Hệ thống/Thủ kho gắn trạng thái **`Sắp hết hàng`** và gửi đề nghị mua hàng (PR) trước 10:00 sáng hôm sau.
- Khi `Ton_Hien_Tai <= 50% Ton_Toi_Thieu`: Gắn trạng thái **`Cần nhập gấp`**, báo trực tiếp Trưởng kho để đôn đốc Mua hàng giao khẩn.
""",
        "SOP-04_An_Toan_Kho_PCCC_Va_Xe_Nang.md": """# SOP-04: Nội Quy An Toàn Lao Động Kho, PCCC Và Vận Hành Xe Nâng

## 1. Trang bị bảo hộ lao động (PPE) bắt buộc khi vào kho
- Mọi nhân sự và khách vào kho bắt buộc mang **Giày bảo hộ mũi thép** và **Áo phản quang/Đồng phục kho**.
- Khi làm việc tại **Khu B (Kho Hóa chất & Sơn)**: Bắt buộc đeo thêm **Mặt nạ phòng độc 3M 6200 kèm phin lọc hữu cơ 6001** và găng tay chống hóa chất khi sang chiết hoặc kiểm tra thùng sơn/dung môi.

## 2. Quy định vận hành Xe nâng (Forklift)
- Chỉ nhân sự có **Chứng chỉ vận hành xe nâng** còn hiệu lực (`Đặng Quốc Tuấn` - Ca Sáng Ext 107; `Lý Văn Hải` - Ca Chiều Ext 111) mới được phép điều khiển xe nâng.
- Tốc độ tối đa trong lối đi kho: **5 km/h**; ngoài sân bãi Gate 1-2: **10 km/h**. Bấm còi cảnh báo tại mọi ngã tư kệ hàng.
- Kiểm tra phanh, còi, đèn cảnh báo, càng nâng và mức pin/dầu đầu mỗi ca làm việc. Không nâng hàng quá tải trọng hoặc chở người trên càng nâng.

## 3. Phòng cháy chữa cháy & Xử lý tràn đổ hóa chất (Khu B)
- Tuyệt đối không hút thuốc, không mang bật lửa hoặc phát sinh tia lửa hàn cắt trong phạm vi **15 mét** quanh Khu B.
- Nhiệt độ Khu B luôn duy trì dưới **30°C** (khu bảo quản mỡ chịu nhiệt & keo kỹ thuật duy trì < 25°C), bật quạt thông gió liên tục.
- **Khi xảy ra rò rỉ / tràn đổ sơn, dung môi hoặc dầu thủy lực:**
  1. Cô lập khu vực, tắt nguồn nhiệt/điện gần điểm tràn.
  2. Mang đầy đủ PPE, dùng **Bộ ứng cứu tràn đổ hóa chất (Spill Kit - đặt tại đầu kệ B1)** gồm phao quây và cát/tấm thấm hút chuyên dụng để thu gom. Không xịt nước trực tiếp làm loang dung môi!
  3. Gọi ngay Thủ kho Hóa chất (`Lê Thị Bích Ngọc` - Ext 103 / `0912.556.321`) và Trưởng kho (`Nguyễn Văn Thành` - Ext 101 / `0903.112.456`).
""",
    }

    created_paths: list[Path] = []
    for filename, content in sops.items():
        path = SOP_DIR / filename
        if not path.exists() or force:
            path.write_text(content.strip() + "\n", encoding="utf-8")
        created_paths.append(path)
    return created_paths


def ensure_sample_data() -> None:
    """Chỉ đảm bảo cấu trúc thư mục sẵn sàng; không tự sinh dữ liệu mẫu giả lập để tránh trộn lẫn với dữ liệu kho thật."""
    ensure_directories()
