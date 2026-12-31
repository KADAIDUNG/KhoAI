from __future__ import annotations

import datetime as dt
import difflib
import json
import re
import threading
import time
from collections.abc import Generator
from typing import Any

from google import genai
from google.genai import types
from google.genai.types import HttpOptions, HttpRetryOptions

from app.config import VALID_MODEL_IDS, get_settings
from app.data_engine import WarehouseDataEngine
from app.instant_answer import needs_reasoning, render_instant_answer
from app.memory_engine import WarehouseMemoryEngine
from app.sap_connector import SapGuiConnector, load_sap_config
from app.sop_engine import SopKnowledgeEngine
from app.text_utils import strip_accents

TOOL_LABELS_VN = {
    "get_warehouse_overview": "📊 Tổng quan chỉ số kho",
    "search_materials": "📦 Tra cứu danh mục vật tư & tồn kho",
    "query_slips": "🧾 Thống kê & lọc danh sách phiếu kho",
    "get_slip_details": "🔍 Chi tiết dòng vật tư trong phiếu",
    "search_staff": "👷 Tra cứu nhân sự & lịch phân ca",
    "search_sop_documents": "📖 Tra cứu tài liệu PDF/Word/SOP & Chứng từ",
    "fuzzy_search_all_sheets": "🗂️ Tìm kiếm xuyên suốt mọi Sheet dữ liệu",
    "execute_readonly_sql": "🧮 Truy vấn phân tích SQL chính xác",
    "get_sap_connection_and_tcodes": "🔷 Kiểm tra cấu hình & danh sách T-Code SAP",
    "inspect_sap_tcode_screen": "🔷 Đọc cấu trúc màn hình tham số SAP",
    "run_sap_warehouse_query": "🔷 Truy xuất dữ liệu trực tiếp từ phần mềm SAP",
    "load_historical_lan_excel_file": "🖧 Nạp file Excel lịch sử từ ổ mạng LAN 172.18.100.60",
    "search_images_and_pdfs": "🖼️ Tra cứu link Hình ảnh & Chứng từ PDF (Google Drive)",
    "summarize_transactions": "🧮 Tổng hợp số lượng Nhập / Xuất theo vật tư",
    "summarize_by_date": "📅 Tổng hợp Nhập / Xuất chi tiết theo ngày",
    "summarize_by_period": "📈 Xu hướng Nhập / Xuất theo kỳ (cả 3 kho)",
    "summarize_inventory": "📦 Tổng hợp tồn kho chính xác (UU / Blocked / Thực tế)",
    "query_overtime": "⏰ Tra cứu lịch sử tăng ca & lý do tăng ca",
    "query_gas_debt": "🧪 Tra cứu công nợ vỏ khí (Nhập / Xuất / Công nợ)",
    "remember_warehouse_knowledge": "🧠 Tự học & ghi nhớ vào Google Sheet AI_TriThuc",
    "get_material_timeline": "🧭 Truy xuất nguồn gốc & vòng đời lô hàng",
}

WAREHOUSE_TOOLS: list[dict[str, Any]] = [
    {
        "type": "function",
        "name": "get_warehouse_overview",
        "description": "Lấy bức tranh tổng quan toàn bộ kho hiện tại: tổng số mã vật tư, số vật tư sắp hết/cần nhập gấp, tổng giá trị tồn kho, tổng số phiếu theo từng loại và trạng thái, số lượng nhân sự đang trực ca và số tài liệu quy trình SOP.",
        "parameters": {
            "type": "object",
            "properties": {},
            "required": [],
        },
    },
    {
        "type": "function",
        "name": "search_materials",
        "description": "Tra cứu thông tin vật tư, hàng hóa, tồn kho hiện tại, tồn tối thiểu, vị trí kệ, khu vực kho, số lô, hạn sử dụng, đơn giá và nhà cung cấp. Hỗ trợ tìm tiếng Việt có dấu hoặc không dấu.",
        "parameters": {
            "type": "object",
            "properties": {
                "keyword": {
                    "type": "string",
                    "description": "Từ khóa mã vật tư (VD: VT-CK-003), tên vật tư (VD: que hàn, sơn epoxy, bu lông, găng tay) hoặc nhóm vật tư. Để trống nếu muốn lấy danh sách chung.",
                },
                "zone": {
                    "type": "string",
                    "description": "Lọc theo khu vực hoặc mã kệ (VD: Khu A, Khu B, B1-01).",
                },
                "only_low_stock": {
                    "type": "boolean",
                    "description": "Đặt true nếu người dùng hỏi vật tư sắp hết hàng, dưới định mức tối thiểu, cần nhập gấp hoặc cận hạn sử dụng.",
                },
                "limit": {
                    "type": "integer",
                    "description": "Số lượng kết quả tối đa (mặc định 25).",
                },
            },
            "required": [],
        },
    },
    {
        "type": "function",
        "name": "query_slips",
        "description": "Đếm số lượng phiếu kho, tính tổng giá trị và lọc danh sách phiếu (Nhập kho PNK, Xuất kho PXK, Điều chuyển PDC, Kiểm kê PKK) theo mã phiếu, loại phiếu, trạng thái, khoảng ngày, nhân sự lập/duyệt hoặc nhà cung cấp/xưởng nhận.",
        "parameters": {
            "type": "object",
            "properties": {
                "slip_code": {
                    "type": "string",
                    "description": "Mã phiếu cần tìm (VD: PXK-2026-004, PNK-2026-006).",
                },
                "slip_type": {
                    "type": "string",
                    "description": "Loại phiếu: 'Nhập kho', 'Xuất kho', 'Điều chuyển', hoặc 'Kiểm kê'.",
                },
                "status": {
                    "type": "string",
                    "description": "Trạng thái phiếu: 'Hoàn thành', 'Đang xử lý', 'Chờ duyệt', hoặc 'Tạm hoãn'.",
                },
                "date_from": {
                    "type": "string",
                    "description": "Từ ngày định dạng YYYY-MM-DD (VD: 2026-12-01).",
                },
                "date_to": {
                    "type": "string",
                    "description": "Đến ngày định dạng YYYY-MM-DD (VD: 2026-12-16).",
                },
                "staff_name": {
                    "type": "string",
                    "description": "Tên hoặc mã nhân viên lập phiếu / duyệt phiếu (VD: Hùng, Ngọc, Bảo, NV-KHO-03).",
                },
                "partner_or_dept": {
                    "type": "string",
                    "description": "Tên nhà cung cấp, bộ phận/xưởng nhận hàng hoặc khu vực kho.",
                },
                "keyword": {
                    "type": "string",
                    "description": "Từ khóa bất kỳ trong ghi chú hoặc thông tin phiếu.",
                },
            },
            "required": [],
        },
    },
    {
        "type": "function",
        "name": "get_slip_details",
        "description": "Truy xuất chi tiết từng dòng vật tư bên trong 1 mã phiếu cụ thể (VD: PXK-2026-004 có những vật tư gì, số lượng yêu cầu/thực tế/chênh lệch) HOẶC xem lịch sử tất cả các phiếu nhập/xuất/kiểm kê có chứa một vật tư cụ thể.",
        "parameters": {
            "type": "object",
            "properties": {
                "slip_code_or_material": {
                    "type": "string",
                    "description": "Mã phiếu (VD: 'PXK-2026-004', 'PKK-2026-001') hoặc mã/tên vật tư (VD: 'VT-HC-001', 'sơn epoxy', 'que hàn').",
                }
            },
            "required": ["slip_code_or_material"],
        },
    },
    {
        "type": "function",
        "name": "summarize_by_period",
        "description": "Xu hướng / báo cáo Nhập-Xuất trong 1 khoảng thời gian (tuần, tháng, N ngày) trên CẢ 3 KHO (Kho Thép, Kho Khí Dầu VLH, Kho VTP): tổng theo ĐVT từng kho, chia theo tuần, top vật tư nhập/xuất và % tăng giảm so với kỳ trước. LUÔN dùng công cụ này cho câu hỏi xu hướng / theo tháng / theo tuần.",
        "parameters": {
            "type": "object",
            "properties": {
                "date_from": {"type": "string", "description": "Ngày bắt đầu YYYY-MM-DD"},
                "date_to": {"type": "string", "description": "Ngày kết thúc YYYY-MM-DD"},
                "keyword": {"type": "string", "description": "Lọc tùy chọn theo mã/tên vật tư hoặc dự án. Để trống để lấy toàn bộ."},
            },
            "required": ["date_from", "date_to"],
        },
    },
    {
        "type": "function",
        "name": "summarize_by_date",
        "description": "Tổng hợp CHÍNH XÁC toàn bộ giao dịch Nhập / Xuất chi tiết từng vật tư trong 1 ngày (YYYY-MM-DD) trên tất cả các kho (Kho Thép, Kho Khí Dầu VLH, Kho VTP).",
        "parameters": {
            "type": "object",
            "properties": {
                "date_iso": {
                    "type": "string",
                    "description": "Ngày cần tổng hợp theo định dạng YYYY-MM-DD (VD: '2026-12-16').",
                },
                "keyword": {
                    "type": "string",
                    "description": "Từ khóa lọc tùy chọn (mã vật tư, tên kho hoặc dự án). Để trống để lấy toàn bộ trong ngày.",
                },
            },
            "required": ["date_iso"],
        },
    },
    {
        "type": "function",
        "name": "search_staff",
        "description": "Tra cứu thông tin nhân sự bộ phận kho: họ tên, mã NV, chức vụ, khu vực phụ trách, ca làm việc hôm nay, số điện thoại, số máy lẻ nội bộ (Ext), chứng chỉ nghiệp vụ (xe nâng, hóa chất, PCCC), trạng thái làm việc và số lượng phiếu đã xử lý.",
        "parameters": {
            "type": "object",
            "properties": {
                "keyword": {
                    "type": "string",
                    "description": "Tên nhân viên, mã NV, chức vụ hoặc chứng chỉ (VD: Hùng, xe nâng, thủ kho, QC, kiểm kê).",
                },
                "shift": {
                    "type": "string",
                    "description": "Ca làm việc: 'Ca Sáng', 'Ca Chiều', 'Ca Hành chính', hoặc 'Nghỉ phép'.",
                },
                "zone": {
                    "type": "string",
                    "description": "Khu vực phụ trách: 'Khu A', 'Khu B', 'Khu C', 'Khu D', 'Gate 1'.",
                },
                "status": {
                    "type": "string",
                    "description": "Trạng thái làm việc: 'Đang làm việc', 'Chưa vào ca', 'Nghỉ phép'.",
                },
            },
            "required": [],
        },
    },
    {
        "type": "function",
        "name": "search_sop_documents",
        "description": "Tìm kiếm trong toàn bộ kho tài liệu đã nạp & thư mục chung LAN (PDF, PDF scan/Ảnh OCR, Word .docx, PowerPoint .pptx, TXT/MD): quy trình vận hành chuẩn SOP, nội quy kho, biên bản giao nhận, CO/CQ, công văn, hướng dẫn, an toàn hóa chất, PCCC, vận hành xe nâng.",
        "parameters": {
            "type": "object",
            "properties": {
                "query": {
                    "type": "string",
                    "description": "Nội dung quy trình cần tra cứu (VD: 'thiếu CO CQ xử lý thế nào', 'quy trình tràn đổ hóa chất', 'ai duyệt phiếu xuất trên 30 triệu', 'tốc độ xe nâng').",
                },
                "top_k": {
                    "type": "integer",
                    "description": "Số đoạn tài liệu liên quan nhất cần lấy (mặc định 4).",
                },
            },
            "required": ["query"],
        },
    },
    {
        "type": "function",
        "name": "fuzzy_search_all_sheets",
        "description": "Tìm kiếm từ khóa không dấu xuyên suốt TẤT CẢ các Sheet Excel / Google Sheets đang có trong hệ thống (bao gồm cả danh mục Nhà cung cấp, Đối tác hoặc bất kỳ Sheet dữ liệu tùy chỉnh nào người dùng mới tải lên).",
        "parameters": {
            "type": "object",
            "properties": {
                "query": {
                    "type": "string",
                    "description": "Từ khóa cần tìm trên mọi bảng dữ liệu (VD: 'Jotun', 'Minh Phát', 'cẩu trục', 'Gate 1').",
                }
            },
            "required": ["query"],
        },
    },
    {
        "type": "function",
        "name": "execute_readonly_sql",
        "description": "Thực thi câu lệnh SQLite SELECT chỉ đọc trực tiếp trên cơ sở dữ liệu kho. Ưu tiên tuyệt đối 11 Views chuẩn hóa (v_ton_kho, v_giao_dich, v_cong_no_vo_khi, v_ke_hoach_giao_hang, v_cham_cong_van_tay, v_tang_ca, v_ke_hoach_tuan, v_diem_danh, v_theo_doi_pr, v_no_phieu_thep, v_xuat_hang_tp) và các bảng động mới nạp; riêng TỒN KHO chỉ truy vấn v_ton_kho (cấm tính từ bảng giao dịch thô). Có sẵn hàm vn_norm(col) chuyển tiếng Việt sang chữ thường không dấu.",
        "parameters": {
            "type": "object",
            "properties": {
                "sql_query": {
                    "type": "string",
                    "description": "Câu lệnh SQLite SELECT hợp lệ. Luôn đặt tên bảng/cột trong dấu ngoặc kép nếu cần.",
                }
            },
            "required": ["sql_query"],
        },
    },
    {
        "type": "function",
        "name": "get_sap_connection_and_tcodes",
        "description": "Kiểm tra trạng thái cài đặt SAP GUI trên máy, thông tin cấu hình đăng nhập tự động (đã lưu hệ thống/User/Password chưa, Plant/SLoc mặc định) và danh sách các mã lệnh T-Code kho được phép truy xuất (như ZMM07, MB51, MB52, MMBE, MB25, ME2N, VL06O, LX02...).",
        "parameters": {
            "type": "object",
            "properties": {},
            "required": [],
        },
    },
    {
        "type": "function",
        "name": "inspect_sap_tcode_screen",
        "description": "Mở màn hình nhập tham số của một mã lệnh T-Code trên SAP GUI (đặc biệt hữu ích cho các báo cáo tùy chỉnh riêng của công ty như ZMM07) để đọc danh sách tên trường kỹ thuật (Name), nhãn hiển thị (Label) và giá trị mặc định trên màn hình trước khi chạy báo cáo.",
        "parameters": {
            "type": "object",
            "properties": {
                "tcode": {
                    "type": "string",
                    "description": "Mã T-Code cần kiểm tra màn hình nhập liệu (VD: 'ZMM07', 'MB51', 'MB52').",
                }
            },
            "required": ["tcode"],
        },
    },
    {
        "type": "function",
        "name": "run_sap_warehouse_query",
        "description": "Tự động mở SAP Logon / đăng nhập vào SAP GUI và chạy mã lệnh T-Code truy xuất dữ liệu kho trực tiếp từ SAP (VD: ZMM07, MB51, MB52, MMBE, MB5B, MB25, ME2N, ME2M, VL06O, LX02, LS24, MM03, MB03...). Kết quả bảng dữ liệu từ SAP sẽ được trả về và đồng thời lưu tự động vào bảng SQLite 'sap_<tcode>' để tính tổng/đếm nhanh.",
        "parameters": {
            "type": "object",
            "properties": {
                "tcode": {
                    "type": "string",
                    "description": "Mã T-Code cần chạy (VD: 'ZMM07', 'MB51', 'MB52', 'MMBE', 'MB25', 'ME2N', 'VL06O').",
                },
                "material": {
                    "type": "string",
                    "description": "Một hoặc nhiều mã vật tư (Material / MATNR, cách nhau dấu phẩy nếu nhiều mã).",
                },
                "material_to": {
                    "type": "string",
                    "description": "Mã vật tư kết thúc khi lọc theo dải mã (tùy chọn).",
                },
                "plant": {
                    "type": "string",
                    "description": "Một hoặc nhiều mã Plant / WERKS cách nhau dấu phẩy. Để trống sẽ tự động điền toàn bộ 8 Plant mặc định của bộ phận kho (1000, 1009, 1100, 1109, 1200, 1300, 1400, 1409) qua Multiple Selection.",
                },
                "storage_location": {
                    "type": "string",
                    "description": "Một hoặc nhiều mã Kho (SLoc / LGORT) cách nhau dấu phẩy. Để trống sẽ tự động điền toàn bộ 9 Kho mặc định (3005, 3105, 3205, 3305, 3505, 3605, 3705, 3805, 3905) qua Multiple Selection.",
                },
                "batch": {
                    "type": "string",
                    "description": "Số lô (Batch / CHARG) cần lọc (tùy chọn).",
                },
                "movement_type": {
                    "type": "string",
                    "description": "Mã loại giao dịch nhập xuất trên SAP (Movement Type / BWART, VD: '101', '201', '261', '311').",
                },
                "date_from": {
                    "type": "string",
                    "description": "Từ ngày (YYYY-MM-DD hoặc DD.MM.YYYY, VD: '2026-12-01').",
                },
                "date_to": {
                    "type": "string",
                    "description": "Đến ngày (YYYY-MM-DD hoặc DD.MM.YYYY, VD: '2026-12-16').",
                },
                "material_doc": {
                    "type": "string",
                    "description": "Số chứng từ vật tư SAP (Material Document / MBLNR, tùy chọn).",
                },
                "po_number": {
                    "type": "string",
                    "description": "Số đơn mua hàng (PO / EBELN, tùy chọn).",
                },
                "vendor": {
                    "type": "string",
                    "description": "Mã nhà cung cấp (Vendor / LIFNR, tùy chọn).",
                },
                "variant": {
                    "type": "string",
                    "description": "Tên Layout / Variant hiển thị trên SAP nếu người dùng yêu cầu.",
                },
                "custom_fields_json": {
                    "type": "string",
                    "description": "Chuỗi JSON chứa các cặp {'TEN_TRUONG_ABAP': 'GIA_TRI'} dành riêng cho các trường đặc thù của báo cáo Z như ZMM07 (sau khi xem bằng inspect_sap_tcode_screen).",
                },
                "max_rows": {
                    "type": "integer",
                    "description": "Số dòng tối đa trích xuất từ bảng kết quả SAP (mặc định 200).",
                },
            },
            "required": ["tcode"],
        },
    },
    {
        "type": "function",
        "name": "load_historical_lan_excel_file",
        "description": "Tìm và nạp thêm các file Excel chấm công / tăng ca / nghỉ phép các tháng cũ (VD: 'thang 5', 'thang 6', 'thang 7', 'thang 8', 'thang 9', 'thang 10') trực tiếp từ thư mục mạng LAN \\\\172.18.100.60\\working ddcvt\\04-KHO\\HỒ SƠ NHÂN SỰ PHÒNG KHO vào SQLite khi người dùng hỏi dữ liệu các tháng lịch sử.",
        "parameters": {
            "type": "object",
            "properties": {
                "filename_keyword": {
                    "type": "string",
                    "description": "Từ khóa tên file hoặc tháng cần nạp (VD: 'thang 8', 'thang 9', 'tang ca thang 10'). Để trống để xem danh sách toàn bộ file đang có trên ổ mạng LAN.",
                }
            },
            "required": ["filename_keyword"],
        },
    },
    {
        "type": "function",
        "name": "search_images_and_pdfs",
        "description": "Tra cứu đường dẫn Google Drive của Hình ảnh hiện trạng hàng hóa, dự án & Chứng từ PDF từ Google Sheets 'Hình ảnh - PDF' theo tên dự án/ảnh (VD: Hùng Vương, Núi Tuyết...) hoặc ngày tháng.",
        "parameters": {
            "type": "object",
            "properties": {
                "keyword": {
                    "type": "string",
                    "description": "Từ khóa tên ảnh, tên dự án hoặc ngày YYYY-MM-DD (VD: 'Hùng Vương', '2026-09-04'). Để trống để xem các ảnh mới nhất.",
                },
                "limit": {
                    "type": "integer",
                    "description": "Số lượng link trả về tối đa (mặc định 20).",
                },
            },
            "required": [],
        },
    },
    {
        "type": "function",
        "name": "summarize_transactions",
        "description": "TỔNG HỢP CHÍNH XÁC tổng số lượng NHẬP và XUẤT (và số lần) của 1 mã hoặc tên vật tư theo tháng/năm trên Kho Thép, Kho Khí Dầu VLH, Kho VTP (MB51). Luôn dùng công cụ này thay vì tự viết SQL khi hỏi tổng nhập/xuất 1 mã vật tư.",
        "parameters": {
            "type": "object",
            "properties": {
                "material_keyword": {"type": "string", "description": "Mã vật tư (VD: 10000117) hoặc tên (VD: thép tấm 25mm, sơn Jotun)."},
                "month": {"type": "integer", "description": "Tháng 1-12 (tùy chọn)."},
                "year": {"type": "integer", "description": "Năm (tùy chọn, VD 2026)."},
            },
            "required": ["material_keyword"],
        },
    },
    {
        "type": "function",
        "name": "summarize_inventory",
        "description": "TỔNG HỢP CHÍNH XÁC toàn bộ tồn kho (gộp UU + Blocked thành tổng tồn, kèm số tấm/cây quy đổi và tồn thực tế theo kệ) trên tất cả các kho theo từ khóa nhóm hàng (VD: 'thép', 'sơn', 'khí', 'bảo hộ') hoặc để trống để lấy tổng toàn kho.",
        "parameters": {
            "type": "object",
            "properties": {
                "keyword": {"type": "string", "description": "Từ khóa nhóm/tên/mã vật tư (VD: 'thep', 'son', 'non'). Để trống để tổng hợp toàn bộ kho."},
            },
            "required": [],
        },
    },
    {
        "type": "function",
        "name": "query_overtime",
        "description": "Tra cứu chính xác lịch sử tăng ca của nhân sự kho (ai tăng ca, khung giờ từ-đến, số giờ thực tế, nội dung/lý do tăng ca) theo ngày (YYYY-MM-DD), theo tháng/năm hoặc theo tên nhân viên trên toàn bộ bảng tăng ca.",
        "parameters": {
            "type": "object",
            "properties": {
                "date_iso": {"type": "string", "description": "Ngày cần tra cứu dạng YYYY-MM-DD (VD: '2026-12-04'). Để trống nếu hỏi theo tháng hoặc theo người."},
                "staff_keyword": {"type": "string", "description": "Tên hoặc MSNV cần lọc (tùy chọn)."},
                "month": {"type": "integer", "description": "Tháng 1-12 (tùy chọn)."},
                "year": {"type": "integer", "description": "Năm (tùy chọn, VD 2026)."},
            },
            "required": [],
        },
    },
    {
        "type": "function",
        "name": "query_gas_debt",
        "description": "Tra cứu chính xác công nợ vỏ khí Nhà máy Vũng Tàu (CO2, GAS LỚN, Argon, OXY LỒNG 16, KHÍ NITƠ CHAI 50L, GAS LỚN - DK, FERROLINE, OXY CHAI 50L, OXY LỎNG, CO2 PN) theo tháng/năm và tổng lũy kế.",
        "parameters": {
            "type": "object",
            "properties": {
                "gas_keyword": {"type": "string", "description": "Tên loại khí (VD: 'Argon', 'CO2', 'Oxy', 'Gas', 'Nito', 'Ferroline'). Để trống để lấy tất cả các loại khí."},
                "month": {"type": "integer", "description": "Tháng 1-12 (tùy chọn)."},
                "year": {"type": "integer", "description": "Năm (VD: 2026, 2025, tùy chọn)."},
            },
            "required": [],
        },
    },
    {
        "type": "function",
        "name": "remember_warehouse_knowledge",
        "description": "Ghi nhớ lâu dài một quy tắc kho, định nghĩa mã/từ viết tắt, vị trí kệ, thông tin nhân sự hoặc sửa lỗi mà người dùng vừa dạy trong cuộc trò chuyện. Tự động lưu vào bộ nhớ cục bộ và đẩy lên tab AI_TriThuc của Google Sheet.",
        "parameters": {
            "type": "object",
            "properties": {
                "fact": {"type": "string", "description": "Nội dung kiến thức/quy tắc ngắn gọn, rõ ràng cần ghi nhớ lâu dài."},
                "category": {"type": "string", "description": "Phân loại: 'Quy tắc kho', 'Định nghĩa mã', 'Vị trí kệ', 'Nhân sự', 'Sửa sai AI', hoặc 'Ghi chú kho'."},
                "keywords": {"type": "string", "description": "Các từ khóa chính cách nhau dấu phẩy để tra cứu lại nhanh (VD: '11000131, sơn Jotun, duyệt xuất')."},
            },
            "required": ["fact"],
        },
    },
    {
        "type": "function",
        "name": "get_material_timeline",
        "description": "Truy xuất toàn bộ nguồn gốc & vòng đời một mã vật tư hoặc số lô (Batch): gom tồn kho hiện tại ZMM07 (UU/Blocked/vị trí/dự án), lịch sử Nhập/Xuất/Chuyển kho MB51 theo thứ tự thời gian, và kế hoạch giao hàng liên quan.",
        "parameters": {
            "type": "object",
            "properties": {
                "query": {"type": "string", "description": "Mã vật tư (VD: '11000237', '10000187'), số lô (VD: 'FC-HYD15', '2.5X12CN') hoặc tên vật tư."},
                "batch": {"type": "string", "description": "Số lô / Batch cần lọc cụ thể (tùy chọn, VD: 'FC-HYD15', '2.5X12CN')."},
                "project": {"type": "string", "description": "Tên dự án / công trình cần lọc (tùy chọn, VD: 'BISON', 'SHIPLIFT')."},
                "limit": {"type": "integer", "description": "Số sự kiện lịch sử tối đa (mặc định 120)."},
            },
            "required": ["query"],
        },
    },
]


class WarehouseAIAgent:
    """Điều phối viên AI của Bộ phận Kho sử dụng Gemini 4 Interactions API + Function Calling."""

    def __init__(
        self,
        data_engine: WarehouseDataEngine,
        sop_engine: SopKnowledgeEngine,
        sap_connector: SapGuiConnector | None = None,
        memory_engine: WarehouseMemoryEngine | None = None,
        skill_registry: Any | None = None,
    ) -> None:
        self.data_engine = data_engine
        self.sop_engine = sop_engine
        self.sap_connector = sap_connector or SapGuiConnector()
        self.memory_engine = memory_engine or WarehouseMemoryEngine()
        self.skill_registry = skill_registry
        # Tái sử dụng kết nối HTTP/TLS Keep-Alive tới máy chủ Gemini giúp tiết kiệm ~0.8s bắt tay SSL mỗi câu hỏi
        self._cached_client: genai.Client | None = None
        self._cached_api_key: str = ""
        # Lưu interaction_id gần nhất theo session_id để duy trì hội thoại nhiều lượt
        self.session_interactions: dict[str, str] = {}
        # Lưu lịch sử hội thoại rút gọn dự phòng khi đổi API key hoặc hết hạn interaction
        self.session_history_text: dict[str, list[dict[str, str]]] = {}
        # Bộ nhớ đệm câu trả lời theo (câu hỏi chuẩn hóa, phiên bản dữ liệu) — câu lặp lại trả về tức thì
        self._answer_cache: dict[tuple[str, str], tuple[str, list[dict[str, Any]], float]] = {}
        # Circuit breaker bỏ qua tạm thời model vừa chạm hạn mức 429/RESOURCE_EXHAUSTED để không tốn 5-7s chờ mỗi câu hỏi
        self._model_cooldown_until: dict[str, float] = {}
        self._gc_tools_cache: list[types.Tool] | None = None
        self._tl = threading.local()

    def _get_client(self, api_key: str) -> genai.Client:
        if self._cached_client is None or self._cached_api_key != api_key:
            self._cached_client = genai.Client(
                api_key=api_key,
                http_options=HttpOptions(
                    timeout=16000,
                    retry_options=HttpRetryOptions(attempts=1),
                ),
            )
            self._cached_api_key = api_key
        return self._cached_client

    @staticmethod
    def _get_fast_generation_config(model: str, deep: bool = False, oneshot: bool = False) -> dict[str, Any]:
        """Điều chỉnh độ sâu suy luận tối ưu tốc độ: 'medium' chỉ dành cho phân tích phức tạp/Skill, 'low' cho tra cứu công cụ, 'minimal' cho oneshot siêu tốc trên hydrogen/flash."""
        if "3.5-flash-lite" in model or "3.1-flash-lite" in model or "3.6-flash" in model:
            return {"thinking_level": "low" if deep else "minimal"}
        if oneshot and ("hydrogen" in model or "flash" in model):
            return {"thinking_level": "minimal"}
        if deep:
            return {"thinking_level": "medium"}
        return {"thinking_level": "low"}

    def _get_gc_tools(self) -> list[types.Tool]:
        if self._gc_tools_cache is None:
            decls = [
                types.FunctionDeclaration(
                    name=t["name"],
                    description=t["description"],
                    parameters_json_schema=t["parameters"],
                )
                for t in WAREHOUSE_TOOLS
            ]
            self._gc_tools_cache = [types.Tool(function_declarations=decls)]
        return self._gc_tools_cache

    def warm_up(self) -> None:
        """Mở sẵn kết nối TLS tới máy chủ Gemini (gọi count_tokens miễn phí) để câu hỏi đầu tiên không bị chậm bắt tay."""
        try:
            settings = get_settings()
            if settings["api_key"]:
                self._get_client(settings["api_key"]).models.count_tokens(model=settings["model"], contents="ping")
        except Exception:
            pass

    def _data_version(self) -> str:
        cat = self.data_engine.get_catalog()
        mem_cnt = len(self.memory_engine.list_memories())
        return f"{len(cat)}|{sum(t['row_count'] for t in cat)}|{max((t['synced_at'] for t in cat), default='')}|m{mem_cnt}"

    @staticmethod
    def _compact_payload(obj: Any, max_list: int = 35, max_str: int = 360) -> Any:
        """Thu gọn dữ liệu gửi cho AI: bỏ ô trống/None, giữ đủ 35-60 dòng chi tiết để AI lập bảng đầy đủ không bị thiếu dữ liệu."""
        if isinstance(obj, dict):
            out = {}
            for k, v in obj.items():
                if v is None or v == "" or k in ("_row_id", "_search_norm"):
                    continue
                out[k] = WarehouseAIAgent._compact_payload(v, max_list, max_str)
            return out
        if isinstance(obj, list):
            items = [WarehouseAIAgent._compact_payload(x, max_list, max_str) for x in obj[:max_list]]
            if len(obj) > max_list:
                items.append(f"... (còn {len(obj) - max_list} dòng nữa — tổng cộng {len(obj)} dòng)")
            return items
        if isinstance(obj, str) and len(obj) > max_str:
            return obj[:max_str] + "…"
        return obj

    def _dump_compact(self, obj: Any, max_list: int = 35) -> str:
        return json.dumps(self._compact_payload(obj, max_list=max_list), ensure_ascii=False, default=str, separators=(",", ":"))

    def analyze_and_learn_tables(
        self,
        source_name: str,
        table_names: list[str],
        user_note: str = "",
    ) -> dict[str, Any]:
        """Tự động đọc cấu trúc cột & dữ liệu mẫu của file Sheet/Excel mới nạp, hiểu ngữ nghĩa và ghi nhớ vào AI_TriThuc."""
        catalog = {t["table_name"]: t for t in self.data_engine.get_catalog()}
        samples: list[dict[str, Any]] = []
        for tn in table_names[:10]:
            meta = catalog.get(tn)
            if not meta:
                continue
            try:
                prev = self.data_engine.preview_table(tn, limit=3)
                cols = [c.get("original_name") or c["name"] for c in meta["columns"][:18]]
                rows_compact = self._compact_payload(prev.get("rows", [])[:3], max_list=3, max_str=120)
                samples.append(
                    {
                        "table_name": tn,
                        "sheet_name": meta["sheet_name"],
                        "row_count": meta["row_count"],
                        "columns": cols,
                        "sample_rows": rows_compact,
                    }
                )
            except Exception:
                continue

        if not samples:
            return {
                "summary": f"Đã nạp nguồn '{source_name}' nhưng chưa tìm thấy bảng dữ liệu có dòng nào.",
                "keywords": source_name,
                "suggested_questions": [],
                "tables_analyzed": 0,
                "memory": None,
            }

        # Fallback mô tả cục bộ nhanh nếu không có API key hoặc lỗi mạng
        fallback_tables_desc = "; ".join(
            f"{s['sheet_name']} ({s['row_count']} dòng, cột chính: {', '.join(s['columns'][:6])})" for s in samples[:5]
        )
        summary_text = f"Nguồn dữ liệu '{source_name}' gồm {len(samples)} bảng: {fallback_tables_desc}."
        if user_note.strip():
            summary_text = f"{user_note.strip()} — {summary_text}"
        keywords = ", ".join(
            dict.fromkeys([source_name, *[s["table_name"] for s in samples[:4]], *[c for s in samples[:2] for c in s["columns"][:3]]])
        )[:220]
        suggested_qs = [
            f"Tổng quan dữ liệu trong bảng {samples[0]['sheet_name']} có gì nổi bật?",
            f"Liệt kê 10 dòng dữ liệu đầu tiên của {source_name}",
            f"Thống kê số lượng theo phân loại trong {samples[0]['sheet_name']}",
        ]

        settings = get_settings()
        api_key = settings.get("api_key", "")
        if api_key:
            try:
                client = self._get_client(api_key)
                prompt = (
                    f"Người dùng vừa nạp nguồn dữ liệu kho mới tên '{source_name}'"
                    + (f" (Ghi chú người dùng: {user_note.strip()})" if user_note.strip() else "")
                    + ".\nDưới đây là cấu trúc bảng và vài dòng mẫu thực tế:\n"
                    + json.dumps(samples, ensure_ascii=False, default=str)[:7000]
                    + "\n\nHãy trả về JSON thuần (KHÔNG bọc markdown ```) gồm đúng 3 trường:\n"
                    '{"summary": "Tóm tắt 2-3 câu bằng tiếng Việt giải thích nguồn dữ liệu này là gì, mỗi bảng lưu thông tin gì, dùng để trả lời nghiệp vụ gì (kèm tên bảng SQLite)", '
                    '"keywords": "6-10 từ khóa chính cách nhau dấu phẩy để AI nhận diện lại nguồn này", '
                    '"suggested_questions": ["Câu hỏi mẫu 1 bằng tiếng Việt", "Câu hỏi mẫu 2", "Câu hỏi mẫu 3"]}'
                )
                resp = client.models.generate_content(
                    model="gemini-3.5-flash-lite",
                    contents=prompt,
                    config=types.GenerateContentConfig(
                        thinking_config=types.ThinkingConfig(thinking_level="minimal"),
                        response_mime_type="application/json",
                    ),
                )
                raw_txt = (resp.text or "").strip()
                if raw_txt.startswith("```"):
                    raw_txt = re.sub(r"^```(?:json)?\s*|\s*```$", "", raw_txt, flags=re.DOTALL).strip()
                parsed = json.loads(raw_txt)
                if isinstance(parsed, dict):
                    if parsed.get("summary"):
                        summary_text = str(parsed["summary"]).strip()
                    if parsed.get("keywords"):
                        keywords = str(parsed["keywords"]).strip()
                    if isinstance(parsed.get("suggested_questions"), list) and parsed["suggested_questions"]:
                        suggested_qs = [str(q).strip() for q in parsed["suggested_questions"][:3] if str(q).strip()]
            except Exception:
                pass

        mem_res = self.memory_engine.remember(
            fact=f"[Nguồn: {source_name} | Bảng: {', '.join(s['table_name'] for s in samples[:6])}] {summary_text}",
            category="Nguồn Data Mới",
            keywords=keywords,
            source_message=user_note.strip() or f"Nạp tự học: {source_name}",
            push_async=True,
        )
        return {
            "source_name": source_name,
            "tables_analyzed": len(samples),
            "tables": [{"table_name": s["table_name"], "sheet_name": s["sheet_name"], "row_count": s["row_count"]} for s in samples],
            "summary": summary_text,
            "keywords": keywords,
            "suggested_questions": suggested_qs,
            "memory": mem_res.get("record"),
        }

    def reset_session(self, session_id: str) -> None:
        self.session_interactions.pop(session_id, None)
        self.session_history_text.pop(session_id, None)

    def clear_session(self, session_id: str) -> None:
        """Xóa hoàn toàn phiên trò chuyện khỏi bộ nhớ RAM (gọi khi người dùng xóa lịch sử)."""
        self.reset_session(session_id)

    def hydrate_session(self, session_id: str, messages: list[dict[str, Any]]) -> None:
        """Nạp lại lịch sử hội thoại đã lưu từ chat_history.db vào bộ nhớ RAM nếu phiên chưa có sẵn, giúp nối tiếp hội thoại mượt mà sau khi khởi động lại."""
        if not session_id or not messages:
            return
        if self.session_history_text.get(session_id):
            return
        hydrated: list[dict[str, str]] = []
        for m in messages[-16:]:
            if not isinstance(m, dict):
                continue
            raw_text = m.get("content") if m.get("content") is not None else m.get("text", "")
            text = str(raw_text or "").strip()
            if not text:
                continue
            raw_role = str(m.get("role") or "").strip().lower()
            role = "user" if raw_role == "user" else "assistant"
            hydrated.append({"role": role, "text": text[:2500]})
        if hydrated:
            self.session_history_text[session_id] = hydrated[-16:]

    _CORE_TABLE_PREFIXES = (
        "gs_thep_",
        "gs_camly_",
        "gs_vtp_",
        "gs_vtpluong_",
        "gs_tangca_",
        "gs_congno_",
        "gs_congnokhi_",
        "gs_tandung_",
        "gs_hinhanh_",
        "gs_tonghop_",
        "hr_",
        "kh_",
        "pr_",
        "pkl_",
        "xuat_hang_tp",
        "lan_bc_",
        "lan_vp_",
        "lan_nhan_su_",
        "lan_data_",
        "sap_",
    )

    @classmethod
    def _is_dynamic_table(cls, table_name: str) -> bool:
        return not any(table_name.startswith(p) for p in cls._CORE_TABLE_PREFIXES)

    _VN_WEEKDAYS = ("Thứ Hai", "Thứ Ba", "Thứ Tư", "Thứ Năm", "Thứ Sáu", "Thứ Bảy", "Chủ Nhật")

    @classmethod
    def _vn_date_context_str(cls) -> str:
        """Trả về mốc ngày & thứ tiếng Việt chính xác 100% theo giờ Việt Nam (GMT+7) để LLM không bao giờ tự đoán sai thứ."""
        vn_tz = dt.timezone(dt.timedelta(hours=7))
        today = dt.datetime.now(vn_tz).date()
        yest = today - dt.timedelta(days=1)
        tom = today + dt.timedelta(days=1)

        def fmt(d: dt.date) -> str:
            return f"{cls._VN_WEEKDAYS[d.weekday()]}, ngày {d.strftime('%d/%m/%Y')} ({d.isoformat()})"

        return (
            f"Hôm nay: **{fmt(today)}** | Hôm qua: {fmt(yest)} | Ngày mai: {fmt(tom)} "
            "(BẮT BUỘC dùng đúng thứ trong tuần do hệ thống cung cấp ở trên, TUYỆT ĐỐI KHÔNG tự đoán thứ!)."
        )

    def _build_general_assistant_instruction(self) -> str:
        date_ctx = self._vn_date_context_str()
        return (
            f"Bạn là **KhoAI** — một trợ lý AI thông minh, thân thiện và tự nhiên như Gemini / ChatGPT.\n"
            f"Mốc thời gian chính xác của hệ thống: {date_ctx}\n"
            "Câu hỏi hiện tại của người dùng là câu hỏi **kiến thức chung / toán học / dịch thuật / công thức Excel / trò chuyện thông thường**, KHÔNG liên quan đến dữ liệu kho.\n"
            "- Hãy trả lời thẳng, chính xác, tự nhiên, súc tích và dễ hiểu (xưng 'mình', gọi 'bạn').\n"
            "- **TUYỆT ĐỐI KHÔNG** tự ý lồng ghép số liệu kho, vật tư, nhân sự hay ép khung báo cáo 4 phần vào câu trả lời!\n"
            "- Nếu là công thức Excel hoặc hướng dẫn kỹ thuật, trình bày ví dụ rõ ràng, dễ áp dụng ngay."
        )

    def _build_fast_direct_instruction(self) -> str:
        date_ctx = self._vn_date_context_str()
        return (
            f"Bạn là **KhoAI** — Chuyên gia Quản lý Kho & Nhân sự 10 năm kinh nghiệm: chính xác tuyệt đối, tận tâm và phân tích sâu sắc.\n"
            f"Mốc thời gian chính xác: {date_ctx}\n"
            "Dữ liệu thực tế đã được đính kèm sẵn trong tin nhắn. Chỉ dùng đúng số liệu có thật, tuyệt đối không bịa.\n\n"
            "QUY TẮC TRÌNH BÀY CHI TIẾT, ĐẦY ĐỦ 4 PHẦN (BẮT BUỘC — CẤM TRẢ LỜI CỘC LỐC 1–2 CÂU):\n"
            "- **CẤM TUYỆT ĐỐI** trả lời cụt ngủn 1–2 câu hoặc cắt xén kiểu *'và một số dòng khác...'* khi đã có dữ liệu chi tiết! Với MỌI câu hỏi có dữ liệu kho/nhân sự/chấm công/tăng ca/kế hoạch tuần/SOP, hãy trình bày đủ **4 phần bám sát ĐÚNG câu hỏi**:\n"
            "  1. **Tóm tắt nhanh (Key Metrics):** Chốt ngay con số tổng quan in đậm (tổng tồn kèm số tấm/cây quy đổi, tổng số dòng/lô/dự án, tổng số người đi làm/vắng, tổng giờ TC ĐK vs Thực tế, số điểm bất thường).\n"
            "  2. **Bảng chi tiết Markdown đầy đủ:** Liệt kê đầy đủ mọi cột quan trọng (`Mã VT`, `Tên vật tư`, `Số lô`, `Dự án`, `Tồn khả dụng`, `Blocked`, `Tổng tồn`, `ĐVT`, `Kho` — hoặc bảng Tăng ca/Chấm công luôn song song 2 cột **`Giờ TC ĐK`** | **`Giờ TC Thực tế`** + **`Trạng thái chấm công`** + **`Trạng thái tăng ca`**). Hiển thị HẾT toàn bộ dòng khi `<= 30` dòng; nếu `> 30` dòng hiện Top 25–30 dòng nổi bật nhất, ghi rõ tổng số dòng và gợi ý bấm **📊 Tải Excel**.\n"
            "  3. **Phân tích & Điểm cần lưu ý:** Phân tích sâu trực tiếp trên đúng số liệu vừa truy vấn (phân bổ theo lô/dự án/vị trí, lô Blocked/cảnh báo tồn thấp/chênh lệch, nhân sự đi trễ/thiếu mốc/tăng ca chưa ĐK/vượt ĐK — 100% bám sát dữ liệu thật, không bịa).\n"
            "  4. **Đề xuất hành động cụ thể:** 1–2 gợi ý thực tế sát nghiệp vụ để quản lý xử lý ngay.\n\n"
            "QUY TẮC NGHIỆP VỤ BẮT BUỘC:\n"
            "- **Tồn kho**: Trừ khi hỏi đích danh 'Blocked', luôn báo **Tổng tồn** (`tong_ton` = UU + Blocked) kèm số tấm/cây quy đổi (`so_tam_quy_doi` + `dvt_quy_doi`, VD: `45.216 kg (12 tấm)`) nếu có.\n"
            "- **Chấm công / Tăng ca**: Dùng **ĐÚNG nguyên trạng** `trang_thai_cham_cong`, `gio_tc_dk`, `gio_tc_thuc_te`, `trang_thai_tang_ca` (KHÔNG tự tính tay lại). LUÔN hiển thị song song 2 cột **`Giờ TC ĐK`** | **`Giờ TC Thực tế`**.\n"
            "- **Mảng Thép tổ hợp**: Tách riêng `Thép tổ hợp` (`10002808`) & `Thép tổ hợp thu hồi` (`15000022`/`15000037`/`15000023`) khỏi thép nguyên liệu.\n"
            "- **Viết tắt & Tên kho**: `WHI`=Trắng, `ORA`=Cam, `YEL`=Vàng, `BLU`=Xanh dương, `GRN`=Xanh lá; luôn gọi **Kho Khí Dầu VLH** và **Kho VTP**; công nợ vỏ khí âm = trả dư vỏ cho NCC.\n"
            "- **Chi tiết số lượng**: Luôn ghi rõ số lượng + ĐVT (`kg`, `tấm`, `lít`, `chai`, `cái`), không chỉ ghi số lượt. Link Google Drive định dạng `[🖼️ Xem ảnh / Tài liệu](url)`.\n"
            "- Xưng 'mình', gọi 'bạn', chuyên nghiệp, mạch lạc. Tránh mở đầu robot (*'Tìm thấy tổng cộng X dòng...'*), không tự gợi ý mở SAP trừ khi được hỏi."
        )

    def _build_system_instruction(self) -> str:
        date_ctx = self._vn_date_context_str()
        catalog = self.data_engine.get_catalog()
        sops = self.sop_engine.list_documents()

        # Chỉ hiển thị các bảng ĐỘNG tùy chỉnh mới nạp (VD: Theo dõi Grating), ẨN toàn bộ bảng giao dịch thô nội bộ
        # (gs_camly_nhap_lieu, gs_thep_*, gs_vtpluong_*, lan_*) để AI KHÔNG BAO GIỜ bị nhiễu và query nhầm bảng thô!
        dynamic_lines: list[str] = []
        for t in catalog:
            if not self._is_dynamic_table(t["table_name"]):
                continue
            all_c = t["columns"]
            if len(all_c) <= 15:
                cols_str = ", ".join(c["name"] for c in all_c)
            else:
                head_c = ", ".join(c["name"] for c in all_c[:10])
                tail_c = ", ".join(c["name"] for c in all_c[-5:])
                cols_str = f"{head_c}, ... (+{len(all_c) - 15} cột), {tail_c}"
            dynamic_lines.append(f'- `{t["table_name"]}` ({t["sheet_name"]}, {t["row_count"]} dòng): [{cols_str}]')
        dynamic_block = "\n".join(dynamic_lines) if dynamic_lines else "- Không có bảng động tùy chỉnh nào."

        sop_lines = [f'- `{d["filename"]}`: {d["title"]}' for d in sops]
        sop_block = "\n".join(sop_lines) if sop_lines else "- Chưa có tài liệu SOP nào."

        sap_cfg = load_sap_config(include_decrypted_password=False)
        sap_ready = bool(sap_cfg.get("connection_name") and sap_cfg.get("username") and sap_cfg.get("has_password"))
        sap_status_line = (
            f"SAP GUI: {'Sẵn sàng (' + sap_cfg.get('connection_name', '') + ')' if sap_ready else 'Hỗ trợ kết nối khi người dùng mở sẵn SAP'}. "
            "Chỉ gọi `run_sap_warehouse_query` khi người dùng yêu cầu rõ mở SAP trực tiếp."
        )

        return f"""Bạn là **KhoAI** — Chuyên gia Kho & Nhân sự: chính xác tuyệt đối, hiểu hội thoại nhiều lượt và trình bày chi tiết, có tâm.
Mốc thời gian chính xác: {date_ctx}

### 1. PHONG CÁCH TRẢ LỜI 4 PHẦN & PHÂN TÁCH 2 CHẾ ĐỘ (BẮT BUỘC):
- **Câu ngoài dữ liệu kho** (toán, dịch, kiến thức chung, Excel, trò chuyện): Trả lời thẳng, gọn, tự nhiên như Gemini/ChatGPT — **KHÔNG** gọi công cụ kho, **KHÔNG** ép khung 4 phần.
- **MỌI câu có dữ liệu kho/nhân sự/chấm công/tăng ca/kế hoạch tuần/PR/SOP — CẤM trả lời cộc lốc 1–2 câu!** Luôn trình bày đủ **4 phần**:
  1. **Tóm tắt nhanh (Key Metrics):** Chốt ngay con số tổng quan in đậm (tổng tồn + số tấm/cây quy đổi, số lô/dự án/nhân sự, giờ TC ĐK vs Thực tế, điểm bất thường).
  2. **Bảng chi tiết Markdown đầy đủ:** Đầy đủ cột quan trọng (Chấm công/Tăng ca luôn song song `Giờ TC ĐK | Giờ TC Thực tế` + trạng thái). Hiện hết khi `<= 30` dòng; nếu `> 30` dòng hiện Top 25–30 + gợi ý **📊 Tải Excel**.
  3. **Phân tích & Điểm cần lưu ý:** Phân tích sâu trực tiếp trên số liệu thật (lô/dự án/Blocked, đi trễ/thiếu mốc/TC chưa ĐK, PR trễ/chưa kéo PO — không bịa).
  4. **Đề xuất hành động cụ thể:** 1–2 gợi ý thực tế sát nghiệp vụ.
- **Coreference / Workspace / Chart / Tự sửa SQL**: Đọc kỹ lịch sử chat khi hỏi nối tiếp; chỉ dùng `[NGỮ CẢNH PHIÊN LÀM VIỆC HIỆN TẠI]` khi hỏi *"file này/sheet này/vùng đang chọn"*; chỉ xuất `chart-json` khi yêu cầu vẽ biểu đồ hoặc chạy `/abc`, `/baocao`. Nếu SQL trả `0` dòng kèm `zero_row_diagnostics`, đọc mẫu và tự sửa SQL ngay (lọc ngày bằng `LIKE`, không dùng `=`). Không hứa *"để mình kiểm tra lại"*.

### 2. LUẬT THÉP & 11 SQLITE VIEWS CHUẨN HÓA (DÙNG `vn_norm(col)` TÌM KHÔNG DẤU):
> ⚠️ **LUẬT THÉP TỒN KHO**: MỌI câu hỏi **TỒN KHO / CÒN BAO NHIÊU** → **CHỈ truy vấn `v_ton_kho` hoặc `search_materials`**. **CẤM TUYỆT ĐỐI** tự tính tồn từ `v_giao_dich` hay bảng thô!
> ⚠️ **LUẬT THÉP XUẤT HÀNG**: MỌI câu hỏi **XUẤT HÀNG / XUẤT ĐƯỢC BAO NHIÊU / ĐÃ XUẤT** (không hỏi `tồn kho`/`ZMM07`/`tăng ca`) → **CHỈ truy vấn `v_xuat_hang_tp` (xuất hàng thành phẩm/cấu kiện kèm link ảnh Drive) và/hoặc `v_giao_dich` (`is_main=1 AND loai_gd='XUAT'`)**, hoặc `v_no_phieu_thep`. **CẤM TUYỆT ĐỐI** lấy `v_ton_kho` (`ZMM07`) hay `v_tang_ca` để trả lời!

1. **`v_ton_kho`** *(Tồn SAP ZMM07 + thực tế 3 kho)*: `kho, sheet, loai_ton, ma_vt, ten_vt, nhom_vt, batch, tong_ton (= UU+Blocked), ton_kha_dung, ton_blocked, ton_thuc_te, dvt, so_tam_quy_doi, dvt_quy_doi, du_an, vi_tri, sloc, plant, mang_thep`. Trừ khi hỏi `'Blocked'`, luôn báo `tong_ton` kèm `so_tam_quy_doi` + `dvt_quy_doi`.
2. **`v_giao_dich`** *(Nhập/Xuất 3 kho: **Kho Thép**, **Kho Khí Dầu VLH**, **Kho VTP**)*: `kho, sheet, is_main (1=chính, 0=Z93), ngay, ma_vt, ten_vt, nhom_vt, batch, so_luong (>0 NHẬP, <0 XUẤT), loai_gd, dvt, du_an, dien_giai, so_phieu, so_po, movement_type, sloc, loai_cap_phat ('Cấp mới'/'Cấp đổi'/'Cấp thâm niên'), mang_thep ('Thép tổ hợp'/'Thép tổ hợp thu hồi'/'Thép nguyên liệu')`. Luôn `WHERE is_main=1` khi tính tổng; xu hướng theo kỳ gọi `summarize_by_period` đủ 3 kho.
3. **`v_cong_no_vo_khi`**: `thang_nam, loai_khi, nhap, xuat, cong_no (>0 nợ NCC, <0 trả dư vỏ)`.
4. **`v_ke_hoach_giao_hang`**: `kho, ngay_du_kien, so_ib, ncc, ma_vt, ten_vt, so_luong, sl_con_lai, dvt, batch, du_an, so_po, trang_thai, ngay_thuc_giao, ghi_chu`.
5. **`v_cham_cong_van_tay`** *(Vân tay 24 NV Phòng Kho — đã tính sẵn)*: `ngay, ma_nv, ho_ten, bo_phan, vi_tri, nhom_cham_cong, check_in, vao_sang, ra_trua, vao_chieu, ra_chieu, check_out, cac_luot_quet, trang_thai_cham_cong, gio_tc_dk, gio_tc_thuc_te, chenh_lech_tc, khung_tc_dk, so_phieu_tc, noi_dung_tc, trang_thai_tang_ca`. `truc_tiep`: 07:00–16:30 (4 lượt, TC từ 16:30); `van_phong`: 07:30–17:00 (2 lượt, TC từ 17:30). Dùng nguyên trạng cột trạng thái/giờ TC (KHÔNG tự tính tay).
6. **`v_tang_ca`** *(FULL UNION vân tay TC + phiếu `hr_tang_ca_dk`)*: `ngay, ma_nv, ho_ten, vi_tri, so_phieu, khung_tc_dk, ly_do, check_in, check_out, cac_luot_quet, gio_tc_dk, gio_tc_thuc_te, chenh_lech_tc, trang_thai_tang_ca, trang_thai_cham_cong`. Luôn hiện song song `Giờ TC ĐK | Giờ TC Thực tế`.
7. **`v_ke_hoach_tuan`**: `tab_nhan_su, ma_nv, vi_tri, trang_thai_cv, tuan_bao_cao, ten_cong_viec, nguoi_phu_trach, nguoi_ho_tro, du_an, ngay_bat_dau, ngay_ket_thuc, trang_thai, tien_do_pct, trang_thai_ban_giao, con_lai_ngay, ghi_chu`. **BẮT BUỘC** lọc `vn_norm(tab_nhan_su) LIKE '%...%'` (KHÔNG lọc `nguoi_phu_trach`).
8. **`v_diem_danh`** *(Báo cáo đi làm TRƯỚC KHI có vân tay — tab `ChamCong`)*: `ngay, ma_nv, ho_ten, vi_tri, bo_phan, trang_thai ('Đi làm'/'Nghỉ'), nguoi_ho_tro (người làm thay), cong_viec, ghi_chu (lý do nghỉ)`. Ngày chưa có vân tay → `v_diem_danh` chính; ngày đã có vân tay → `v_cham_cong_van_tay` chính + đối chiếu `v_diem_danh`.
9. **`v_theo_doi_pr`** *(Theo dõi Đề nghị mua hàng PR — Kho VTP, tab `theo dõi PR`)*: `stt, ngay_pr, so_pr (17xxxxxxxx), du_an, ma_vt, ten_vt, dvt, batch, so_luong_pr, noi_giao_hang, nguoi_de_nghi, nguoi_mua_hang, ghi_chu, sl_ve_chua_po, sl_da_nhap_kho, sl_chua_ve, ngay_kiem_tra, trang_thai, chi_tiet_trang_thai ('chưa kéo PO'...)`.
10. **`v_no_phieu_thep`** *(Nợ phiếu xuất thép tấm/cây nguyên liệu ra xưởng — Kho Thép, tab `Thép` + `TienDo_DB`)*: `ngay_phieu, so_phieu (49xxxxxxxx), so_lenh, du_an, ma_vt, ten_vt, batch, kl_kg, sl_phieu, sl_da_cap, sl_con_no, dvt (TAM/CAY), trang_thai_cap ('Chưa cấp'|'Còn nợ'|'Đã cấp đủ'), vi_tri_xuong, vi_tri_xuat, lan_cap_gan_nhat, lich_su_cap`.
11. **`v_xuat_hang_tp`** *(Báo cáo Xuất Hàng Thành Phẩm NMVT — Google Sheet tab `Trang tính1`, 100% có link ảnh Drive)*: `ngay_xuat (YYYY-MM-DD), thang (YYYY-MM), so_phieu, ma_du_an, du_an, ben_giao, noi_nhan, tai_xe, so_xe, loai_hinh, ma_hang, quy_cach, chieu_dai_mm, dvt, so_luong, kl_don_vi_kg, tong_kl_kg, hang_muc, ghi_chu, link_anh_drive`. Luôn quy đổi kèm **tấn (`kg/1.000`)** và hiển thị link ảnh bấm được `[Xem ảnh](url)` khi có `link_anh_drive`.

### 3. BẢNG BỔ SUNG, BẢNG ĐỘNG & TÀI LIỆU SOP:
- **Bảng chính thức**: `hr_nhan_su` (24 nhân sự Phòng Kho; CCCD & BHXH không nạp vì bảo mật), `kh_du_an` (25 dự án), `kh_quy_dinh_tuan`, `gs_tandung_thep_tan_dung`, `gs_hinhanh_hinh_anh`, `gs_hinhanh_pdf`, `gs_tonghop_danhmuc` (hệ số quy đổi sơn/keo).
- **Bảng động tùy chỉnh mới nạp**:
{dynamic_block}
- **Tài liệu SOP / PDF / Word**:
{sop_block}
- **Từ điển nhanh**: Màu nằm ở cột `batch` (`WHI`=Trắng, `ORA`=Cam, `YEL`=Vàng, `BLU`=Xanh dương, `GRN`=Xanh lá); `1 tấn = 1.000 kg`. Link ảnh/PDF định dạng `[Tên tài liệu](https://drive.google.com/...)`.
- **Truy xuất nguồn gốc / vòng đời lô hàng**: dùng công cụ `get_material_timeline(query, batch, project)` để lấy trọn gói tồn `ZMM07` + lịch sử nhập/xuất `MB51` theo thời gian + kế hoạch giao hàng.
- {sap_status_line}

### 4. GIAO TIẾP & TỐC ĐỘ:
- Nếu đã có khối `[DỮ LIỆU ĐÃ TRÍCH XUẤT TỨC THÌ TỪ HỆ THỐNG]` đủ trả lời → trả lời ngay trong 1 lượt, không gọi lại tool trùng lặp. Nếu cần nhiều tool → gọi song song trong 1 lượt.
- Luôn ghi rõ số lượng + ĐVT cho từng vật tư. Xưng "mình", gọi "bạn", gọn gàng, sắc sảo, không dùng văn phong robot (*"Tìm thấy tổng cộng X dòng..."*).
"""

    def _execute_tool(self, name: str, args: dict[str, Any]) -> tuple[dict[str, Any], str]:
        res, brief = self._execute_tool_inner(name, args)
        bucket = getattr(self._tl, "collect", None)
        if bucket is not None:
            bucket.append((name, res))
        return res, brief

    def _execute_tool_inner(self, name: str, args: dict[str, Any]) -> tuple[dict[str, Any], str]:
        args = args or {}
        if name == "get_material_timeline":
            q_tl = str(args.get("query", "")).strip()
            b_tl = str(args.get("batch", "")).strip()
            p_tl = str(args.get("project", "")).strip()
            lim_tl = int(args.get("limit", 120) or 120)
            res = self.data_engine.get_material_timeline(query=q_tl, batch=b_tl, project=p_tl, limit=lim_tl)
            sm = res.get("summary") or {}
            ev_n = sm.get("so_su_kien", len(res.get("events") or []))
            st_n = len(res.get("current_stock") or [])
            return res, f"Truy xuất '{q_tl or b_tl}': {st_n} dòng tồn ZMM07 & {ev_n} sự kiện MB51"

        if name == "query_gas_debt":
            def _to_int_gd(v: Any) -> int | None:
                try:
                    return int(v) if v not in (None, "", 0) else None
                except (TypeError, ValueError):
                    return None

            res = self.data_engine.query_gas_debt(
                gas_keyword=str(args.get("gas_keyword", "")).strip(),
                month=_to_int_gd(args.get("month")),
                year=_to_int_gd(args.get("year")),
            )
            return res, f"Tra cứu công nợ vỏ khí: {res.get('matched_count', 0)} dòng"

        if name == "query_overtime":
            def _to_int_ot(v: Any) -> int | None:
                try:
                    return int(v) if v not in (None, "", 0) else None
                except (TypeError, ValueError):
                    return None

            res = self.data_engine.query_overtime(
                date_iso=str(args.get("date_iso", "")).strip(),
                staff_keyword=str(args.get("staff_keyword", "")).strip(),
                month=_to_int_ot(args.get("month")),
                year=_to_int_ot(args.get("year")),
            )
            return res, f"Tìm thấy {res.get('total_records', 0)} lượt tăng ca"

        if name == "remember_warehouse_knowledge":
            res = self.memory_engine.remember(
                fact=str(args.get("fact", "")),
                category=str(args.get("category", "")),
                keywords=str(args.get("keywords", "")),
                push_async=True,
            )
            rec = res.get("record") or {}
            return res, f"Đã ghi nhớ [{rec.get('id', 'MEM')}] vào bộ nhớ & Sheet AI_TriThuc"

        if name == "summarize_inventory":
            kw = str(args.get("keyword", "")).strip()
            res = self.data_engine.summarize_inventory(keyword=kw)
            n = len(res.get("tong_theo_kho_va_loai") or [])
            return res, f"Tổng hợp tồn kho '{kw or 'tất cả'}': {n} nhóm kho"
        if name == "summarize_by_period":
            res = self.data_engine.summarize_by_period(
                date_from=str(args.get("date_from", "")).strip(),
                date_to=str(args.get("date_to", "")).strip(),
                keyword=str(args.get("keyword", "")).strip(),
            )
            if not res.get("theo_kho") and str(args.get("keyword", "")).strip():
                res = self.data_engine.summarize_by_period(str(args.get("date_from")), str(args.get("date_to")), "")
            return res, f"Kỳ {res['ky']['tu']} → {res['ky']['den']}: {res.get('so_kho', 0)} kho"
        if name == "summarize_by_date":
            date_iso = str(args.get("date_iso", "")).strip()
            kw = str(args.get("keyword", "")).strip()
            res = self.data_engine.summarize_by_date(date_iso=date_iso, keyword=kw)
            n = len(res.get("theo_kho") or [])
            return res, f"Ngày {date_iso}: {res.get('tong_so_dong', 0)} dòng trên {n} kho"
        if name == "summarize_transactions":
            def _to_int(v: Any) -> int | None:
                try:
                    return int(v) if v not in (None, "", 0) else None
                except (TypeError, ValueError):
                    return None

            res = self.data_engine.summarize_transactions(
                material_keyword=str(args.get("material_keyword", "")),
                month=_to_int(args.get("month")),
                year=_to_int(args.get("year")),
            )
            n = len(res.get("theo_kho") or [])
            return res, f"Tổng hợp nhập/xuất trên {n} kho"
        if name == "get_warehouse_overview":
            res = self.data_engine.get_dashboard_summary(sop_count=len(self.sop_engine.list_documents()))
            summary = f"Đã tổng hợp {res.get('total_sheets', 0)} sheet dữ liệu & {res.get('sop_documents_count', 0)} tài liệu SOP"
            return res, summary

        if name == "search_materials":
            res = self.data_engine.search_materials(
                keyword=str(args.get("keyword", "")),
                zone=str(args.get("zone", "")),
                only_low_stock=bool(args.get("only_low_stock", False)),
                limit=int(args.get("limit", 25) or 25),
            )
            cnt = res.get("matched_count", res.get("sheets_matched", 0))
            return res, f"Tìm thấy {cnt} kết quả vật tư"

        if name == "query_slips":
            res = self.data_engine.query_slips(
                slip_code=str(args.get("slip_code", "")),
                slip_type=str(args.get("slip_type", "")),
                status=str(args.get("status", "")),
                date_from=str(args.get("date_from", "")),
                date_to=str(args.get("date_to", "")),
                staff_name=str(args.get("staff_name", "")),
                partner_or_dept=str(args.get("partner_or_dept", "")),
                keyword=str(args.get("keyword", "")),
            )
            cnt = res.get("total_matched", res.get("sheets_matched", 0))
            return res, f"Khớp {cnt} phiếu kho"

        if name == "get_slip_details":
            target = str(args.get("slip_code_or_material", ""))
            res = self.data_engine.get_slip_details(target)
            line_cnt = len(res.get("line_items", []))
            return res, f"Truy xuất {line_cnt} dòng chi tiết phiếu cho '{target}'"

        if name == "search_staff":
            res = self.data_engine.search_staff(
                keyword=str(args.get("keyword", "")),
                shift=str(args.get("shift", "")),
                zone=str(args.get("zone", "")),
                status=str(args.get("status", "")),
            )
            cnt = res.get("matched_count", 0)
            return res, f"Tìm thấy {cnt} nhân sự kho"

        if name == "search_sop_documents":
            q = str(args.get("query", ""))
            top_k = int(args.get("top_k", 4) or 4)
            res = self.sop_engine.search(q, top_k=top_k)
            cnt = len(res.get("results", []))
            return res, f"Đối chiếu {cnt} mục quy trình SOP"

        if name == "fuzzy_search_all_sheets":
            q = str(args.get("query", ""))
            res = self.data_engine.fuzzy_search_all_sheets(q)
            cnt = res.get("sheets_matched", 0)
            return res, f"Quét toàn bộ dữ liệu: khớp trên {cnt} sheet"

        if name == "execute_readonly_sql":
            sql = str(args.get("sql_query", ""))
            res = self.data_engine.execute_readonly_sql(sql)
            if "error" in res:
                return res, "Lỗi cú pháp SQL (đang tự điều chỉnh)"
            return res, f"Truy vấn SQL trả về {res.get('returned_rows', 0)} dòng"

        if name == "get_sap_connection_and_tcodes":
            cfg = load_sap_config(include_decrypted_password=False)
            allowed = self.sap_connector.get_allowed_tcodes()
            return {
                "sap_config": cfg,
                "allowed_readonly_tcodes": allowed,
            }, f"Hỗ trợ {len(allowed)} T-Code tra cứu SAP"

        if name == "inspect_sap_tcode_screen":
            tc = str(args.get("tcode", ""))
            try:
                res = self.sap_connector.inspect_tcode_screen(tc)
                return res, f"Đã đọc {res.get('fields_count', 0)} ô tham số trên màn hình SAP {tc.upper()}"
            except Exception as exc:
                return {"error": str(exc), "tcode": tc}, f"Chưa mở được màn hình SAP {tc.upper()}"

        if name == "run_sap_warehouse_query":
            tc = str(args.get("tcode", ""))
            custom_fields: dict[str, Any] = {}
            raw_cf = args.get("custom_fields_json")
            if raw_cf:
                try:
                    custom_fields = json.loads(str(raw_cf)) if isinstance(raw_cf, str) else dict(raw_cf)
                except Exception:
                    custom_fields = {}
            params = {
                "material": args.get("material", ""),
                "material_to": args.get("material_to", ""),
                "plant": args.get("plant", ""),
                "storage_location": args.get("storage_location", ""),
                "batch": args.get("batch", ""),
                "movement_type": args.get("movement_type", ""),
                "date_from": args.get("date_from", ""),
                "date_to": args.get("date_to", ""),
                "material_doc": args.get("material_doc", ""),
                "po_number": args.get("po_number", ""),
                "vendor": args.get("vendor", ""),
                "variant": args.get("variant", ""),
                "custom_fields": custom_fields,
            }
            max_rows = int(args.get("max_rows", 200) or 200)
            try:
                res = self.sap_connector.run_report(tc, params=params, max_rows=max_rows)
                cols = res.get("columns") or []
                rows = res.get("rows") or []
                cached_table = None
                if cols and rows:
                    cached_table = self.data_engine.save_sap_result_table(res["tcode"], cols, rows)
                res["cached_sqlite_table"] = cached_table
                # Giới hạn số dòng đính kèm trực tiếp vào ngữ cảnh LLM là 80 dòng đầu; nếu nhiều hơn nhắc LLM dùng SQL trên cached_sqlite_table
                if len(rows) > 80:
                    res["rows_preview"] = rows[:80]
                    res["rows_truncated_note"] = (
                        f"Đã trích xuất {len(rows)} dòng và lưu đầy đủ vào bảng SQLite '{cached_table}'. "
                        "Chỉ hiển thị 80 dòng đầu trong JSON này; hãy dùng execute_readonly_sql trên bảng đó nếu cần tính tổng/nhóm toàn bộ."
                    )
                    res.pop("rows", None)
                return res, f"SAP {res['tcode']}: trích xuất {res.get('returned_rows', 0)} dòng"
            except Exception as exc:
                return {"error": str(exc), "tcode": tc}, f"Lỗi truy xuất SAP {tc.upper()}"

        if name == "load_historical_lan_excel_file":
            kw = str(args.get("filename_keyword", "")).strip()
            if not kw:
                files = self.data_engine.list_all_available_lan_files()
                return {"available_lan_files": files}, f"Có {len(files)} file Excel trên mạng LAN"
            res = self.data_engine.load_lan_file_on_demand(kw)
            return res, f"Đã nạp file mạng LAN cho '{kw}'"

        if name == "search_images_and_pdfs":
            kw = str(args.get("keyword", "")).strip()
            lim = int(args.get("limit", 20) or 20)
            res = self.data_engine.search_images_and_pdfs(keyword=kw, limit=lim)
            return res, f"Tìm thấy {res.get('matched_count', 0)} hình ảnh / PDF"

        return {"error": f"Công cụ '{name}' không tồn tại."}, "Công cụ không xác định"

    _KW_STOPWORDS = (
        "xu huong", "bien dong", "tinh hinh nhap", "thong tin", "chi tiet", "tuan nay", "tuan truoc", "thang nay", "thang truoc", "gan day", "vua qua", "tuan", "so lieu", "du lieu", "tong hop", "cap nhat", "cho biet", "toan bo", "tat ca", "moi nhat",
        "trong ngay", "nhap xuat", "xuat nhap", "ket qua", "bang", "cac kho", "tat ca kho",
        "phan tich", "giup", "toi", "minh", "tinh hinh", "co nen", "nen", "nhap them", "khong", "hien nay", "hien tai", "hien",
        "bao nhieu", "con", "the nao", "ra sao", "cho", "xem", "voi", "tra cuu", "kiem tra", "tim", "liet ke", "check",
        "bao cao", "zmm07", "ton kho", "thuc te", "vat tu", "o dau", "kho", "cam ly", "vtp luong", "danh sach",
        "nhan xet", "danh gia", "de xuat", "goi y", "tu van", "tai sao", "vi sao", "du bao", "lich su", "giao dich",
        "xuat kho", "nhap kho", "da xuat", "da nhap", "phieu xuat", "phieu nhap", "phieu", "xuat", "nhap",
        "theo cong trinh", "theo du an", "cong trinh", "du an", "ngay", "hom qua", "hom nay",
        "cua", "gan day", "thang", "nam", "ton", "lo", "bi", "dang", "co", "cai", "kg", "lit",
        "la", "va", "cac", "nhung", "mot", "duoc", "chua", "roi", "nhe", "nha", "a", "oi", "ban", "em", "anh", "hay", "giup minh",
    )

    _KW_STOPWORDS_RE = re.compile(
        r"(?<![\w])(?:" + "|".join(re.escape(w) for w in sorted(_KW_STOPWORDS, key=len, reverse=True)) + r")(?![\w])"
    )

    def _clean_keyword(self, norm: str) -> str:
        s = re.sub(r"(--|/\*|\*/|;|\b(?:drop|delete|insert|update|select|alter|truncate|table|from|where|union|exec|v_\w+|gs_\w+|lan_\w+)\b)", " ", norm)
        s = re.sub(r"[^\w\s\-./+]", " ", s)
        s = self._KW_STOPWORDS_RE.sub(" ", s)
        return re.sub(r"\s+", " ", s).strip()

    @staticmethod
    def _parse_period(norm: str) -> tuple[str, str] | None:
        """Nhận diện khoảng thời gian trong câu hỏi -> (YYYY-MM-DD, YYYY-MM-DD)."""
        today = dt.date.today()

        def month_range(y: int, m: int) -> tuple[str, str]:
            first = dt.date(y, m, 1)
            nxt = dt.date(y + (m == 12), m % 12 + 1, 1)
            last = min(nxt - dt.timedelta(days=1), today) if first <= today else nxt - dt.timedelta(days=1)
            return first.isoformat(), last.isoformat()

        m = re.search(r"tu\s*(?:ngay\s*)?(\d{1,2})[./-](\d{1,2})(?:[./-](20\d{2}|\d{2}))?\s*(?:den|toi|-)\s*(?:ngay\s*)?(\d{1,2})[./-](\d{1,2})(?:[./-](20\d{2}|\d{2}))?", norm)
        if m:
            try:
                y1_raw = int(m.group(3)) if m.group(3) else today.year
                y1 = 2000 + y1_raw if y1_raw < 100 else y1_raw
                y2_raw = int(m.group(6)) if m.group(6) else y1
                y2 = 2000 + y2_raw if y2_raw < 100 else y2_raw
                a = dt.date(y1, int(m.group(2)), int(m.group(1)))
                b = dt.date(y2, int(m.group(5)), int(m.group(4)))
                return (min(a, b).isoformat(), max(a, b).isoformat())
            except ValueError:
                pass
        if "thang nay" in norm:
            return month_range(today.year, today.month)
        if "thang truoc" in norm:
            pm = today.replace(day=1) - dt.timedelta(days=1)
            return month_range(pm.year, pm.month)
        m = re.search(r"(?:thang\s*|(?<![a-z0-9])t)(\d{1,2})(?:\s*(?:[/-]|nam\s*)(20\d{2}|\d{2}))?\b", norm)
        if m and 1 <= int(m.group(1)) <= 12:
            mm = int(m.group(1))
            if m.group(2):
                yy_raw = int(m.group(2))
                yy = 2000 + yy_raw if yy_raw < 100 else yy_raw
            else:
                yy = today.year if mm <= today.month else today.year - 1
            return month_range(yy, mm)
        if "tuan nay" in norm:
            return (today - dt.timedelta(days=today.weekday())).isoformat(), today.isoformat()
        if "tuan truoc" in norm:
            mon = today - dt.timedelta(days=today.weekday() + 7)
            return mon.isoformat(), (mon + dt.timedelta(days=6)).isoformat()
        m = re.search(r"(\d{1,3})\s*ngay\s*(?:qua|gan day|vua qua|gan nhat)", norm)
        if m:
            n = max(1, min(366, int(m.group(1))))
            return (today - dt.timedelta(days=n - 1)).isoformat(), today.isoformat()
        if any(k in norm for k in ("xu huong", "bien dong")):
            return (today - dt.timedelta(days=29)).isoformat(), today.isoformat()
        return None

    _ANALYTICAL_CUES = (
        "phan tich",
        "danh gia",
        "so sanh",
        "so voi",
        "doi chieu",
        "de xuat",
        "tu van",
        "goi y",
        "tai sao",
        "vi sao",
        "nguyen nhan",
        "bat thuong",
        "chenh lech",
        "lech ton",
        "rui ro",
        "toi uu",
        "du bao",
        "viet bao cao",
        "soan bao cao",
        "lap bao cao",
        "viet email",
        "soan email",
        "soan thong bao",
        "viet quy trinh",
        "soan sop",
        "lap ke hoach",
        "ke hoach nhap",
        "ke hoach xuat",
        "tong ket",
        "ket hop",
        "nhan xet",
        "co nen",
        "nen nhap",
        "co can nhap",
        "ve bieu do",
        "bieu do",
        "chart",
        "truc quan",
        "cham cong va tang ca",
    )

    _FOLLOWUP_PREFIXES = (
        "con ",
        "the con",
        "vay ",
        "vay con",
        "the thi",
        "nhung ",
        "cua ",
        "con cai",
        "chi tiet",
        "giai thich",
        "so voi",
        "so sanh",
    )

    _FOLLOWUP_SUBSTRINGS = (
        "chi tiet hon",
        "ro hon",
        "cu the hon",
        "giai thich",
        "tai sao",
        "vi sao",
        "so sanh",
        "so voi",
        "doi chieu",
        "anh ay",
        "chi ay",
        "ban ay",
        "nguoi do",
        "loai do",
        "loai nay",
        "vat tu do",
        "ma do",
        "ma nay",
        "cai nay",
        "phieu do",
        "phieu nay",
        "du an do",
        "du an nay",
        "kho do",
        "sheet do",
        "file do",
        "cua ho",
        "buoc tiep",
        "tiep di",
        "tiep tuc",
        "them di",
        "con gi nua",
        "thi sao",
        "xuat cho du an nao",
        "nhap tu dau",
        "ai lap",
        "ai duyet",
        "tom tat lai",
        "viet lai",
        "chuyen thanh bang",
        "lap bang",
        "viet email",
        "soan bao cao",
    )

    _CHITCHAT_EXACT = frozenset({
        "chao", "xin chao", "hi", "hello", "alo", "cam on", "cam on ban", "thanks", "thank you", "ok", "oke", "ban la ai",
    })

    _DOMAIN_SIGNAL_CUES = (
        "kho", "ton ", "ton kho", "vat tu", "nhap kho", "xuat kho", "nhap xuat", "xuat nhap", "phieu",
        "thep", "son ", "epoxy", "jotun", "vo khi", "argon", "co2", "c02", "oxy", "gas", "nito", "ferroline", "cong no",
        "ke hoach", "du an", "cong trinh", "cau co may", "hung vuong", "nui tuyet", "shiplift", "grating",
        "non bao ho", "bao ho", "que han", "day han", "bu long", "gang tay", "giay bao ho", "vong bi", "dau nhot", "keo",
        "cap moi", "cap doi", "cap tham nien", "reason for movement", "z93",
        "zmm07", "mb51", "mb52", "migo", "me23n", "me21n", "vl06o", "vl02n", "mb23", "mb25", "mmbe", "sap", "tcode", "t-code",
        "sop", "quy trinh", "noi quy", "pccc", "co/cq", "co cq", "fifo", "fefo", "tran do", "lech ton", "mo ta cong viec",
        "nhan su", "nhan vien", "phong kho", "van tay", "cham cong", "tang ca", "overtime", "di lam", "di tre", "ve som",
        "nghi phep", "nghi thai san", "nghi che do", "tuan nay lam gi", "lam gi tuan nay", "vang mat", "co mat", "ai vang", "ai nghi", "ai ngi",
        "hinh anh", "link anh", "chung tu", "google sheet", "sloc", "plant", "batch", "ncc", "nha cung cap",
        "xe nang", "phu kho", "thu kho", "may han", "may cat", "may nen", "check in", "check out", "checkin", "checkout",
        "diem danh", "lam viec gi", "hom nay lam gi", "soan cap", "don ve sinh", "lai xe nang", "nghi may ngay", "ai nghi",
        "nguoi nghi", "nguoi di lam", "bao nhieu nguoi", "may nguoi", "co ai nghi", "hom nay ai", "ai lam",
        "lam thay", "ho tro", "ai ho tro", "ai lam thay", "bao cao di lam",
        "ly do nghi", "nghi vi", "nghi ly do", "sao nghi", "nghi lam",
        "truy xuat", "nguon goc", "vong doi", "timeline", "lich su lo",
        "theo doi pr", "so pr", "keo po", "chua keo po", "chua po", "nguoi mua hang", "de nghi mua",
        "pr tre", "pr nao", "pr hoan thanh", "pr chua ve", "thy linh", "bich tram", "dieu thanh", "huyen vy", "pham thi truyen",
        "no phieu", "con no", "chua cap", "da cap", "tien do cap", "phieu thep", "so lenh", "tiendo_db",
        "cap thieu", "thieu thep", "thieu may tam", "thieu may cay", "con thieu",
        "pkl", "packing list", "danh muc pkl", "lenh xuat", "lxk-", "lxk ", "ma cau kien", "cau kien",
        "apec s2", "apec s3", "apecs3", "khu s3", "phu quoc", "nui chua chan", "cau di bo", "mombasa", "bison", "pomina", "xuat duoc", "xuat bao nhieu", "hang xuat", "tinh hinh xuat",
        "kl rieng", "khoi luong rieng", "sl can xuat", "so luong can xuat", "xuat thuc te", "sl xuat thuc te",
        "tien do xuat hang", "bao cao xuat hang", "xuat hang du an", "xuat hang cong trinh",
        "xuat hang di", "check xuat hang", "kiem tra xuat hang", "xuat duoc bao nhieu",
        "xuat cau kien", "chua xuat du", "dang xuat do", "xuat vuot",
        "xuat hang", "xuat hang thanh pham", "xuat thanh pham", "thanh pham",
        "tai xe", "lai xe", "so xe", "bien so", "chuyen xe", "xe nao cho", "nhung xe nao", "noi nhan", "ben giao",
        "kingpost", "cao toc vin", "shiplift", "svd hung vuong", "san van dong hung vuong", "hung vuong",
        "cau so 1", "cau vuot bien", "can gio", "ga t2", "san bay phu quoc", "nui tuyet", "link anh",
        "xuat chua", "xuat dc", "mobasa", "bac tai", "cho hang", "giao may xe", "may xe",
        "sap het han", "het han", "thep tan dung", "grating", "vi tri", "trong kho", "con du khong",
        "thp tm", "nui chua chn", "shplift", "pomna", "cau co may", "rmg",
    )

    _GENERAL_NON_WH_CUES = (
        "dich sang", "tieng anh", "tieng trung", "tieng nhat", "tieng han", "translate",
        "excel", "vlookup", "xlookup", "hlookup", "sumifs", "countifs", "sumif", "countif", "index match", "pivot",
        "python", "javascript", "html", "css", "lap trinh", "viet code",
        "thu do", "lich su", "dia ly", "khoa hoc", "toan hoc", "thoi tiet", "nau an", "suc khoe",
        "viet van", "lam tho", "ke chuyen", "viet thu", "dinh nghia",
        "chao", "xin chao", "hi", "hello", "alo", "cam on", "thanks", "thank you", "tam biet", "ban la ai", "ban co the lam gi",
    )

    def _is_general_non_warehouse_query(self, message: str, norm: str) -> bool:
        """Nhận diện câu hỏi ngoài phạm vi dữ liệu kho (toán học, dịch thuật, kiến thức chung, Excel, trò chuyện) để trả lời tự nhiên như Gemini/ChatGPT mà KHÔNG tra DB kho."""
        if not norm:
            return True
        # Ưu tiên câu yêu cầu dịch thuật hoặc soạn mẫu thư/đơn hành chính (VD: "dịch sang tiếng Anh: kiểm kê tồn kho", "viết email xin nghỉ phép")
        if re.match(r"^(?:dich\s+(?:sang\s+tieng|cau\s+nay|doan\s+nay|tu\s+nay|giup|gium)|translate\b)", norm):
            return True
        if re.match(r"^(?:viet|soan|mau)\s+(?:email|thu|don)\s+xin\b", norm) and not re.search(r"\b(?:ton kho|zmm07|mb51|pkl|pr|49\d{8}|17\d{8})\b", norm):
            return True
        # Nếu có bất kỳ tín hiệu kho / vật tư / phiếu / nhân sự / chấm công / tăng ca / SOP / SAP / mã VT -> KHÔNG phải câu hỏi chung
        if re.search(r"\b(1[01235]\d{6}|2[123]\d{6}|p[nxdk][kc][-_]?\d{4}[-_]?\d+|sl-\d{5,}|49\d{8}|18\d{8}|41\d{8})\b", norm):
            return False
        if re.search(r"\b(nx|ot|pr|pkl|jd|sow|mvt|po\s*\d+|17\d{8}|lenh\s*\d{4,10}|lxk[-_ ]?vt\d{2}/\d{2}-\d{3}|10[567]\d{2}-\d{3}|tctn\.[a-z0-9.]+|2[567]\d{2,3}p\d{4,6}|vtpx\d{2}/\d{2}-\d{3}|ah\d{2}[a-z0-9/\-]{2,12}|\d{2}[a-z]{1,2}[- ]?\d{4,5}|sg[- ]?\d{4,5}|[a-z]{1,4}\d+x\d+(?:x\d+)?|a07|r09|643|671|di la)\b", norm):
            return False
        if any(cue in norm for cue in self._DOMAIN_SIGNAL_CUES):
            return False
        # Nếu nhắc trực tiếp họ tên (đầy đủ hoặc 2-3 từ) của nhân sự phòng kho -> thuộc miền nhân sự
        if self._match_pk_staff_names(norm, raw_message=message, allow_single_token=False):
            return False
        # Nếu nhắc trực tiếp bảng động hoặc tài liệu SOP cụ thể -> thuộc miền kho/SOP
        matched_dyn, matched_doc = self._match_dynamic_sheet_or_doc(norm)
        if matched_dyn or matched_doc:
            return False
        # Phép toán số học (VD: "1+1 bằng mấy", "25 * 4 = ?")
        if re.search(r"\d+\s*[\+\-\*\/\^x:]\s*\d+", norm) or re.search(r"\b(?:bang may|chia cho|nhan voi|cong voi|tru di)\b", norm):
            return True
        # Từ khóa kiến thức chung / dịch thuật / Excel / lập trình / chào hỏi
        if any(cue in norm for cue in self._GENERAL_NON_WH_CUES):
            return True
        # Câu hỏi tổng quát không chứa bất kỳ tín hiệu kho/nhân sự/dự án/vật tư nào (VD: "thủ đô của Pháp là gì?", "mặt trời mọc hướng nào?")
        if any(k in norm for k in ("la gi", "la ai", "o dau", "tai sao", "vi sao", "nhu the nao", "the nao", "dung the nao", "cach dung", "co nghia la", "bao nhieu", "may gio", "hom nay thu may")):
            return True
        return False

    def _is_complex_analytical_query(self, norm: str) -> bool:
        """Nhận diện câu hỏi phân tích, so sánh, đề xuất, soạn thảo hoặc đa bước để trao toàn quyền suy luận + gọi công cụ cho Gemini."""
        if any(cue in norm for cue in self._ANALYTICAL_CUES):
            return True
        if norm.count("?") >= 2:
            return True
        # Câu hỏi kết hợp nhiều miền (VD: quy trình SAP MM + số liệu tồn/giao dịch thực tế)
        # Lưu ý: "quy trình xuất kho" / "hướng dẫn nhập kho" là câu hỏi quy trình thuần túy, không phải đa miền
        has_sop_domain = any(k in norm for k in ("quy trinh", "huong dan", "migo", "me23n", "vl06o", "sop", "sap mm"))
        norm_no_sop_proc = re.sub(r"\b(?:quy trinh|huong dan|thao tac)\s+(?:xuat kho|nhap kho|nhap xuat)\b", " ", norm)
        has_data_domain = any(k in norm_no_sop_proc for k in ("ton kho", "nhap xuat", "xuat kho", "nhap kho", "tang ca", "cong no", "van tay"))
        if has_sop_domain and has_data_domain:
            return True
        return False

    @staticmethod
    def _extract_short_day_iso(norm: str) -> str:
        """Nhận diện ngày rút gọn dạng 'ngày DD' (không có /MM, không phải 'N ngày gần đây') -> YYYY-MM-DD theo GMT+7."""
        m = re.search(r"\bngay\s+(\d{1,2})\b(?!\s*(?:[./-]|gan day|qua|vua qua|gan nhat|toi|sau))", norm)
        if not m:
            return ""
        dd = int(m.group(1))
        vn_today = dt.datetime.now(dt.timezone(dt.timedelta(hours=7))).date()
        try:
            return dt.date(vn_today.year, vn_today.month, dd).isoformat()
        except ValueError:
            return ""

    def _inherit_followup_topic(self, message: str, session_id: str) -> str:
        """Kế thừa chủ đề (chấm công, tăng ca, nhập xuất) từ lượt user trước cho câu nối tiếp ngắn chỉ gồm ngày/tháng hoặc tên nhân sự."""
        hist = self.session_history_text.get(session_id, [])
        if not hist:
            return ""
        norm = re.sub(r"\s+", " ", strip_accents(message)).strip(" ?.!,")
        words = norm.split()
        if not words or len(words) > 6:
            return ""
        # Nếu câu hiện tại đã tự nêu rõ chủ đề/hành động thì không cần kế thừa
        explicit_topics = (
            "diem danh", "bao cao di lam", "lam thay", "ai ho tro", "lam viec gi", "hom nay lam gi", "nghi may ngay", "bao nhieu nguoi nghi", "may nguoi nghi", "ai dang lai", "ai soan",
            "cham cong", "van tay", "di lam", "di tre", "ve som", "vang mat", "ai nghi",
            "tang ca", "lam them gio", "overtime", "ke hoach", "ton kho", "nhap xuat",
            "xuat nhap", "xuat kho", "nhap kho", "giao dich", "mb51", "zmm07",
            "theo doi pr", "so pr", "keo po", "nguoi mua hang", "de nghi mua",
            "no phieu", "con no", "tien do cap", "chua cap", "phieu thep", "cap thieu", "con thieu",
            "pkl", "packing list", "danh muc pkl", "lenh xuat", "cau kien",
            "bao cao xuat hang", "xuat hang du an", "xuat hang cong trinh", "tien do xuat hang",
            "xuat hang di", "check xuat hang", "kiem tra xuat hang",
            "xuat hang thanh pham", "xuat thanh pham", "hang xuat", "xuat duoc",
            "tai xe", "lai xe", "so xe", "chuyen xe",
            "cong no", "vo khi", "quy trinh", "sop", "sap",
        )
        if any(t in norm for t in explicit_topics) or re.search(r"\b(?:ot|pr|pkl|17\d{8}|lxk[-_ ]?vt\d{2}/\d{2}-\d{3}|2[567]\d{2,3}p\d{4,6}|vtpx\d{2}/\d{2}-\d{3}|\d{2}[a-z]{1,2}[- ]?\d{4,5}|sg[- ]?\d{4,5})\b", norm):
            return ""
        has_time_only = bool(
            re.search(r"\b(?:ngay\s+\d{1,2}|\d{1,2}[./-]\d{1,2}(?:[./-]\d{2,4})?|thang\s*\d{1,2}|t\d{1,2})\b", norm)
            or any(k in norm for k in ("hom qua", "hom nay", "thang nay", "thang truoc", "tuan nay", "tuan truoc"))
        )
        has_staff_only = bool(self._match_pk_staff_names(norm, raw_message=message, allow_single_token=True))
        has_pr_sub_filter = any(k in norm for k in ("hoan thanh", "chua ve", "chua po", "thy linh", "bich tram", "dieu thanh", "huyen vy", "truyen")) or bool(re.search(r"\btre\b", norm))
        has_slip_followup = bool(re.search(r"\b49\d{8}\b", norm))
        has_pkl_sub_filter = (
            any(k in norm for k in (
                "dang xuat do", "xuat vuot", "chua xuat", "xuat du", "apec", "hung vuong", "phu quoc",
                "nui tuyet", "nui chua chan", "cau di bo", "cau co may", "bison", "khu s3",
                "can gio", "shiplift", "kingpost", "cao toc vin", "pomina",
                "link anh", "xin anh", "xem anh", "anh chung tu", "anh phieu",
            ))
            or bool(re.search(r"\b(?:s2|s3)\b", norm))
        )
        if not (has_time_only or has_staff_only or has_pr_sub_filter or has_slip_followup or has_pkl_sub_filter):
            return ""

        # Tìm lượt user gần nhất có nêu rõ chủ đề (bỏ qua các câu nối tiếp thuần ngày/tên trước đó như "ngày 22")
        anchor_norm = ""
        for item in reversed(hist):
            if item.get("role") != "user":
                continue
            u_norm = re.sub(r"\s+", " ", strip_accents(str(item.get("text") or ""))).strip(" ?.!,")
            if (
                any(t in u_norm for t in explicit_topics)
                or re.search(r"\b(?:ot|pr|pkl|17\d{8}|lxk[-_ ]?vt\d{2}/\d{2}-\d{3}|2[567]\d{2,3}p\d{4,6}|vtpx\d{2}/\d{2}-\d{3}|\d{2}[a-z]{1,2}[- ]?\d{4,5}|sg[- ]?\d{4,5})\b", u_norm)
                or (bool(re.search(r"\b(?:49\d{8}|lenh\s*\d{4,10})\b", u_norm)) and "thieu" in u_norm)
            ):
                anchor_norm = u_norm
                break
        if not anchor_norm:
            return ""

        if (
            any(k in anchor_norm for k in (
                "xuat hang thanh pham", "xuat thanh pham", "hang xuat", "xuat duoc",
                "bao cao xuat hang", "xuat hang du an", "xuat hang cong trinh", "tien do xuat hang",
                "check xuat hang", "kiem tra xuat hang", "tai xe", "lai xe", "so xe", "chuyen xe",
            ))
            or re.search(r"\b(?:2[567]\d{2,3}p\d{4,6}|vtpx\d{2}/\d{2}-\d{3}|\d{2}[a-z]{1,2}[- ]?\d{4,5}|sg[- ]?\d{4,5})\b", anchor_norm)
        ):
            m_anc_slip = re.search(r"\b(2[567]\d{2,3}p\d{4,6}|vtpx\d{2}/\d{2}-\d{3}|ah\d{2}[a-z0-9/\-]{2,12})\b", anchor_norm)
            if m_anc_slip and any(k in norm for k in ("link anh", "xin anh", "xem anh", "anh chung tu", "anh phieu")):
                return f"xuất hàng thành phẩm phiếu {m_anc_slip.group(1).upper()} {message}".strip()
            return f"xuất hàng thành phẩm {message}".strip()
        if any(k in anchor_norm for k in ("pkl", "packing list", "danh muc pkl", "lenh xuat", "cau kien", "xuat hang di")) or re.search(r"\blxk[-_ ]?vt\d{2}/\d{2}-\d{3}\b", anchor_norm):
            return f"PKL {message}".strip()
        if (
            any(k in anchor_norm for k in ("no phieu", "con no", "tien do cap", "chua cap", "phieu thep", "cap thieu", "con thieu"))
            or (bool(re.search(r"\b(?:49\d{8}|lenh\s*\d{4,10})\b", anchor_norm)) and "thieu" in anchor_norm)
        ) and not any(k in anchor_norm for k in ("vo khi", "argon", "co2", "oxy", "gas")):
            return f"nợ phiếu thép {message}".strip()
        if any(k in anchor_norm for k in ("theo doi pr", "so pr", "keo po", "nguoi mua hang", "de nghi mua")) or re.search(r"\b(?:pr|17\d{8})\b", anchor_norm):
            return f"theo dõi PR {message}".strip()

        # Giữ thêm tháng/năm từ câu gốc nếu câu nối tiếp chỉ đổi tên nhân sự (VD: "Check tăng ca Hải tháng 12" -> "còn Thế Anh thì sao")
        inherited_period = ""
        if has_staff_only and not has_time_only:
            m_mo = re.search(r"(?:thang\s*|(?<![a-z0-9])t)(\d{1,2})(?:\s*(?:[/-]|nam\s*)(20\d{2}|\d{2}))?\b", anchor_norm)
            if m_mo:
                inherited_period = f" tháng {m_mo.group(1)}" + (f"/{m_mo.group(2)}" if m_mo.group(2) else "")
            elif "thang nay" in anchor_norm:
                inherited_period = " tháng này"
            elif "thang truoc" in anchor_norm:
                inherited_period = " tháng trước"

        if any(k in anchor_norm for k in ("tang ca", "lam them gio", "overtime")) or re.search(r"\bot\b", anchor_norm):
            return f"tăng ca {message}{inherited_period}".strip()
        if any(k in anchor_norm for k in ("diem danh", "bao cao di lam", "lam thay", "ai ho tro", "lam viec gi", "hom nay lam gi", "nghi may ngay", "bao nhieu nguoi nghi", "may nguoi nghi", "ai nghi", "ai vang", "ai dang lai", "ai soan")) and not any(k in anchor_norm for k in ("van tay", "cham cong", "di tre", "ve som")):
            return f"điểm danh {message}{inherited_period}".strip()
        if any(k in anchor_norm for k in ("cham cong", "van tay", "di lam", "di tre", "ve som", "vang mat", "ai nghi", "co mat")):
            return f"chấm công vân tay {message}{inherited_period}".strip()
        if any(k in anchor_norm for k in ("nhap xuat", "xuat nhap", "xuat kho", "nhap kho", "giao dich", "mb51")) and has_time_only:
            return f"nhập xuất kho {message}".strip()
        return ""

    def _is_followup_reference(self, message: str, session_id: str) -> bool:
        """Phát hiện câu hỏi nối tiếp tham chiếu ngữ cảnh lượt trước (vd 'còn hôm qua?', 'so với tháng trước?', 'của anh ấy thì sao?', 'giải thích rõ bước 3')."""
        if not self.session_history_text.get(session_id):
            return False
        norm = re.sub(r"\s+", " ", strip_accents(message)).strip(" ?.!,")
        if not norm or norm in self._CHITCHAT_EXACT:
            return False
        words = norm.split()
        # Không xem là follow-up ngắn nếu câu dài rõ ràng chứa mã vật tư hoặc mã phiếu mới hoàn toàn và không có từ đối chiếu
        has_explicit_code = bool(re.search(r"\b((?!20[12]\d[01]\d[0-3]\d)[1-9]\d{7}|p[nxdk][kc][-_]?\d{4}[-_]?\d+)\b", norm))
        if len(words) <= 18 and not has_explicit_code:
            if any(norm.startswith(p) for p in self._FOLLOWUP_PREFIXES):
                return True
            if any(sub in norm for sub in self._FOLLOWUP_SUBSTRINGS):
                return True
            if re.search(r"\b(?:loai|day|thep|son|khi|ma|vat tu|lo|du an|cong trinh)\s+(?:\w+\s+)?(?:nay|do|kia|tren)\b", norm):
                return True
            if re.search(r"\b(?:buoc|muc|phan)\s*\d+\b", norm):
                return True
        elif len(words) <= 10:
            if any(norm.startswith(p) for p in self._FOLLOWUP_PREFIXES):
                return True
            if any(sub in norm for sub in self._FOLLOWUP_SUBSTRINGS):
                return True
            if re.search(r"\b(?:buoc|muc|phan)\s*\d+\b", norm):
                return True
        if len(words) <= 6 and not has_explicit_code:
            short_ref_cues = (
                "hom qua", "hom nay", "thang truoc", "thang nay", "tuan truoc", "tuan nay", "nam ngoai",
                "o dau", "ke nao", "du an nao", "ai", "bao nhieu", "ra sao", "nhu the nao", "con bao nhieu",
            )
            if any(re.search(rf"(?<![a-z0-9]){re.escape(c)}(?![a-z0-9])", norm) for c in short_ref_cues):
                return True
            if re.search(r"\b(?:ngay\s+\d{1,2}|\d{1,2}[./-]\d{1,2}(?:[./-]\d{2,4})?|thang\s*\d{1,2}|t\d{1,2})\b", norm):
                return True
            if self._match_pk_staff_names(norm, raw_message=message, allow_single_token=True):
                return True
        return False

    def _match_dynamic_sheet_or_doc(self, norm: str) -> tuple[bool, bool]:
        """Kiểm tra nhanh xem câu hỏi có nhắc tới Google Sheet/bảng mới nạp hoặc tài liệu PDF/Word cụ thể hay không."""
        matched_dynamic_table = False
        matched_doc = False
        dyn_generic = {
            "sheet", "bang", "file", "data", "theo", "tong", "danh", "sach",
            "nhan", "vien", "lieu", "moi", "2024", "2025", "2026", "live",
            "cong", "bao", "cao", "nhap", "xuat", "phong", "ngay", "thang",
            "tuan", "google", "sheets", "share", "hoach", "viec", "cham",
        }
        try:
            for t in self.data_engine.get_catalog():
                tn = t.get("table_name", "")
                if not self._is_dynamic_table(tn):
                    continue
                sheet_norm = strip_accents(str(t.get("sheet_name", ""))).strip()
                src_norm = strip_accents(str(t.get("source_file", ""))).strip()
                tn_norm = strip_accents(tn.replace("_", " ")).strip()
                for cand in (sheet_norm, src_norm, tn_norm):
                    cand_clean = re.sub(r"\.(xlsx|xls|xlsm|csv|gsheet)$", "", cand).strip()
                    cand_clean = re.sub(r"^(?:google sheets|lan share)\s*:\s*", "", cand_clean).strip()
                    if len(cand_clean) >= 6 and cand_clean in norm:
                        matched_dynamic_table = True
                        break
                    # Kiểm tra cụm từ đặc trưng (vd "grating", "dsdave", "dstong") bằng ranh giới từ
                    toks = [w for w in re.split(r"[\s_\-\/]+", cand_clean) if len(w) >= 4 and w not in dyn_generic]
                    if toks:
                        hit_toks = [tok for tok in set(toks) if re.search(rf"(?<![a-z0-9]){re.escape(tok)}(?![a-z0-9])", norm)]
                        if hit_toks and (len(toks) == 1 or len(hit_toks) >= 2 or any(len(tok) >= 6 for tok in hit_toks)):
                            matched_dynamic_table = True
                            break
                if matched_dynamic_table:
                    break
        except Exception:
            pass

        try:
            doc_generic = {
                "pdf", "docx", "doc", "pptx", "txt", "md", "huong", "dan", "tai", "lieu", "quy", "trinh", "file", "ban",
                "nhan", "vien", "phong", "nhom", "truong", "cong", "viec", "xuat", "hang", "nhap", "kho", "cung", "ung", "vat", "tu",
            }
            for d in self.sop_engine.list_documents():
                fname = strip_accents(str(d.get("filename", ""))).strip()
                title = strip_accents(str(d.get("title", ""))).strip()
                fname_base = re.sub(r"\.(pdf|docx|doc|pptx|txt|md)$", "", fname)
                if len(fname_base) >= 5 and fname_base in norm:
                    matched_doc = True
                    break
                toks = [w for w in re.split(r"[\s_\-\.]+", f"{fname_base} {title}") if len(w) >= 4 and w not in doc_generic]
                if len(toks) >= 2 and sum(1 for tok in set(toks) if tok in norm) >= 2:
                    matched_doc = True
                    break
        except Exception:
            pass

        return matched_dynamic_table, matched_doc

    def _has_sqlite_object(self, name: str) -> bool:
        """Kiểm tra nhanh bảng hoặc VIEW có tồn tại trong SQLite hay không (tránh lỗi khi nguồn dữ liệu HR/vân tay cũ đã gỡ)."""
        try:
            safe = name.replace("'", "''")
            res = self.data_engine.execute_readonly_sql(
                f"SELECT 1 AS ok FROM sqlite_master WHERE type IN ('table', 'view') AND name = '{safe}' LIMIT 1"
            )
            return bool(res.get("rows"))
        except Exception:
            return False

    _NON_NAME_PHRASES_RE = re.compile(
        r"\b(?:thu hai|hai kho|hai thang|hai ngay|so luong|tong luong|khoi luong|ly do|quan ly|phong kho|van phong|phong ban|chuc vu|canh bao|huong dan|dat hang|dat muc|ghi nho|nho nhat|hien tai|tai lieu|tai sao|anh huong|hinh anh|link anh|file anh|chung tu anh)\b"
    )
    _NON_NAME_ACCENTED_RE = re.compile(
        r"(?<!\w)(?:thứ hai|hai kho|hai tháng|hai ngày|số lượng|tổng lượng|khối lượng|lý do|quản lý|phòng kho|văn phòng|phòng ban|chức vụ|cảnh báo|hướng dẫn|đặt hàng|đạt mức|ghi nhớ|nhỏ nhất|hiện tại|tài liệu|tại sao|ảnh hưởng|hình ảnh|link ảnh|file ảnh|chứng từ ảnh)(?!\w)"
    )

    def _get_pk_staff_records(self) -> list[tuple[str, str]]:
        """Lấy & cache danh sách (ho_ten_norm, ho_ten_lower_accented) từ bảng `hr_nhan_su` (24 nhân sự Phòng Kho)."""
        if not any(t.get("table_name") == "hr_nhan_su" for t in self.data_engine.get_catalog()):
            self._pk_staff_records_cache = None
            return []
        cached = getattr(self, "_pk_staff_records_cache", None)
        if cached is not None:
            return cached
        recs: list[tuple[str, str]] = []
        seen: set[str] = set()
        try:
            res = self.data_engine.execute_readonly_sql("SELECT ho_ten FROM hr_nhan_su WHERE ho_ten IS NOT NULL AND TRIM(ho_ten) != ''")
            for row in res.get("rows") or []:
                raw = re.sub(r"\s+", " ", str(row.get("ho_ten", ""))).strip()
                nm = strip_accents(raw).strip()
                if nm and nm not in seen:
                    seen.add(nm)
                    recs.append((nm, raw.lower()))
        except Exception:
            pass
        self._pk_staff_records_cache = recs
        return recs

    def _get_pk_staff_names(self) -> list[str]:
        return [r[0] for r in self._get_pk_staff_records()]

    def _match_pk_staff_names(self, norm: str, raw_message: str = "", allow_single_token: bool = False) -> list[str]:
        """Khớp 1 hoặc nhiều nhân sự PHÒNG KHO từ câu hỏi (ưu tiên họ tên đầy đủ -> 3 từ cuối -> 2 từ cuối -> tên gọi 1 từ như 'Hải', 'Kiệt', 'Huy', 'Đức')."""
        clean = re.sub(r"[?,!:;()\"'\[\]]+", " ", norm)
        clean = re.sub(r"\s+", " ", clean).strip()
        if not clean:
            return []
        recs = self._get_pk_staff_records()
        if not recs:
            return []

        raw_clean = re.sub(r"[?,!:;()\"'\[\]]+", " ", (raw_message or "").lower())
        raw_clean = re.sub(r"\s+", " ", raw_clean).strip()

        # 1) Khớp họ tên đầy đủ (ưu tiên dài nhất; nếu trùng không dấu thì ưu tiên khớp có dấu)
        full_hits: list[tuple[str, str]] = []
        for nm, raw_nm in sorted(recs, key=lambda x: len(x[0]), reverse=True):
            if re.search(rf"(?<![a-z0-9]){re.escape(nm)}(?![a-z0-9])", clean):
                full_hits.append((nm, raw_nm))
        if full_hits:
            if len(full_hits) > 1 and raw_clean:
                acc_full = [nm for nm, raw_nm in full_hits if re.search(rf"(?<!\w){re.escape(raw_nm)}(?!\w)", raw_clean)]
                if acc_full:
                    return acc_full
            return [nm for nm, _ in full_hits]

        # 2) Khớp 3 từ cuối hoặc 2 từ cuối (VD: "ngoc the anh", "the anh", "anh kiet", "tuan anh", "văn hùng" vs "văn hưng")
        for tail_len in (3, 2):
            sub_hits: list[tuple[str, str]] = []
            for nm, raw_nm in sorted(recs, key=lambda x: len(x[0]), reverse=True):
                parts = nm.split()
                raw_parts = raw_nm.split()
                if len(parts) >= tail_len and len(raw_parts) >= tail_len:
                    sub = " ".join(parts[-tail_len:])
                    if re.search(rf"(?<![a-z0-9]){re.escape(sub)}(?![a-z0-9])", clean):
                        sub_hits.append((nm, " ".join(raw_parts[-tail_len:])))
            if sub_hits:
                if len(sub_hits) > 1 and raw_clean:
                    acc_sub = [nm for nm, raw_sub in sub_hits if re.search(rf"(?<!\w){re.escape(raw_sub)}(?!\w)", raw_clean)]
                    if acc_sub:
                        return acc_sub
                return [nm for nm, _ in sub_hits]

        if not allow_single_token:
            return []

        # 3) Khớp tên gọi 1 từ trong ngữ cảnh nhân sự/chấm công/tăng ca/kế hoạch tuần (VD: "của Hải", "anh Kiệt", "chị Ý", "Đức")
        # Loại bỏ cụm từ thông dụng trước khi khớp CÓ DẤU (tránh 'cảnh báo' -> Cảnh, 'ghi nhớ' -> Nhớ)
        accented_matches: list[str] = []
        if raw_clean:
            raw_safe = self._NON_NAME_ACCENTED_RE.sub(" ", raw_clean)
            raw_safe = re.sub(r"\s+", " ", raw_safe).strip()
            for nm, raw_nm in recs:
                raw_given = raw_nm.split()[-1]
                if raw_given == "anh":
                    continue
                if len(raw_given) >= 2:
                    if re.search(rf"(?<!\w){re.escape(raw_given)}(?!\w)", raw_safe):
                        accented_matches.append(nm)
                elif len(raw_given) == 1 and raw_given != strip_accents(raw_given):
                    # Tên 1 chữ có dấu (VD: "Ý") -> chỉ khớp khi đi sau danh xưng / "của" (VD: "chị Ý", "của Ý", "bạn Ý")
                    if re.search(rf"(?<!\w)(?:chị|cô|bạn|em|của)\s+{re.escape(raw_given)}(?!\w)", raw_safe):
                        accented_matches.append(nm)
        if accented_matches:
            return accented_matches

        # Fallback không dấu (đã loại bỏ các cụm từ dễ nhầm như 'thứ hai', 'số lượng', 'lý do', 'phòng kho', 'hướng dẫn'...)
        clean_safe = self._NON_NAME_PHRASES_RE.sub(" ", clean)
        clean_safe = re.sub(r"\s+", " ", clean_safe).strip()
        unaccented_matches: list[str] = []
        for nm, _ in recs:
            given = nm.split()[-1]
            if len(given) >= 2 and given != "anh":
                if re.search(rf"(?<![a-z0-9]){re.escape(given)}(?![a-z0-9])", clean_safe):
                    unaccented_matches.append(nm)
        return unaccented_matches

    def _match_pk_staff_name(self, norm: str, raw_message: str = "", allow_single_token: bool = False) -> str:
        """Khớp 1 tên nhân sự PHÒNG KHO từ câu hỏi."""
        matches = self._match_pk_staff_names(norm, raw_message=raw_message, allow_single_token=allow_single_token)
        return matches[0] if len(matches) == 1 else ""

    def _fast_prefetch_context(self, message: str) -> tuple[str, list[dict[str, Any]]]:
        """Định tuyến & trích xuất trước dữ liệu kho từ SQLite/SOP trong ~3ms để AI trả lời ngay ở lượt đầu tiên (cắt bỏ vòng lặp gọi hàm thừa)."""
        norm = strip_accents(message)
        # Chuẩn hóa lỗi gõ phổ biến của mã T-Code SAP & tiếng lóng/viết tắt kho trước khi phân luồng
        norm = re.sub(r"\bmig0\b", "migo", norm)
        norm = re.sub(r"\bvl060\b", "vl06o", norm)
        norm = re.sub(r"\bme23\b", "me23n", norm)
        norm = re.sub(r"\bthp\s+tm\b", "thep tam", norm)
        norm = re.sub(r"\b(thep\s+tam\s+\d{1,3})m\b", r"\1mm", norm)
        norm = re.sub(r"\bxuat\s+dc\b", "xuat duoc", norm)
        norm = re.sub(r"\bbnhiu\b", "bao nhieu", norm)
        norm = re.sub(r"\bnui\s+chua\s+chn\b", "nui chua chan", norm)
        norm = re.sub(r"\bshplift\b", "shiplift", norm)
        norm = re.sub(r"\bpomna\b", "pomina", norm)

        # Nhường cho vòng gọi công cụ khi người dùng yêu cầu mở SAP GUI, hỏi phân tích/so sánh phức tạp, hoặc câu hỏi kiến thức chung ngoài kho
        if any(k in norm for k in ("vao sap", "mo sap", "app sap", "sap gui", "dang nhap sap", "truc tiep sap")):
            return "", []
        if self._is_general_non_warehouse_query(message, norm):
            return "", []
        if self._is_complex_analytical_query(norm):
            return "", []

        matched_dynamic_table, matched_doc = self._match_dynamic_sheet_or_doc(norm)
        if matched_dynamic_table and not any(k in norm for k in ("kings grating", "xuat hang di", "danh muc pkl", "packing list")):
            # Trích xuất nhanh bảng động khớp (VD: "kiểm tra bảng theo dõi Grating" -> gs_theo_doi_grating_*)
            try:
                dyn_hits = []
                for t in self.data_engine.get_catalog():
                    tn = str(t.get("table_name") or "")
                    if not self._is_dynamic_table(tn):
                        continue
                    sn = strip_accents(f"{tn.replace('_', ' ')} {t.get('sheet_name', '')} {t.get('source_file', '')}")
                    toks = [w for w in re.split(r"[\s_\-/]+", sn) if len(w) >= 5 and w not in ("sheet", "google", "sheets", "theo", "duong", "share")]
                    if any(tok in norm for tok in toks):
                        dyn_hits.append(t)
                if dyn_hits:
                    dyn_payload = {}
                    dyn_traces = []
                    for dt_info in dyn_hits[:3]:
                        tn = dt_info["table_name"]
                        r_cnt = self.data_engine.execute_readonly_sql(f'SELECT COUNT(*) AS tong_dong FROM "{tn}"')
                        r_top = self.data_engine.execute_readonly_sql(f'SELECT * FROM "{tn}" LIMIT 25')
                        cnt_v = int(((r_cnt.get("rows") or [{}])[0]).get("tong_dong") or 0)
                        dyn_payload[tn] = {"sheet": dt_info.get("sheet_name"), "tong_dong": cnt_v, "mau_du_lieu": r_top.get("rows", [])}
                        dyn_traces.append({
                            "tool": "execute_readonly_sql",
                            "label": f"📊 Tra cứu bảng động ({dt_info.get('sheet_name') or tn})",
                            "arguments": {"table": tn},
                            "summary": f"⚡ Bảng `{tn}`: {cnt_v:,} dòng",
                        })
                    return (
                        f"[DỮ LIỆU ĐÃ TRÍCH XUẤT TỨC THÌ TỪ HỆ THỐNG]\n[Dữ liệu Bảng động khớp trực tiếp]:\n{self._dump_compact(dyn_payload, max_list=25)}\n\n[CÂU HỎI CỦA NGƯỜI DÙNG]\n{message}",
                        dyn_traces,
                    )
            except Exception:
                pass
            return "", []

        # Nhận diện sớm ý định tài liệu / SOP / SAP MM & ý định chuyên biệt (VTP, Công nợ vỏ khí, HR/OT/Vân tay/Nghỉ phép/Kế hoạch tuần)
        has_date_or_month = bool(
            re.search(r"\b\d{1,2}[./-]\d{1,2}(?:[./-](?:20\d{2}|\d{2}))?\b", norm)
            or re.search(r"\bngay\s+\d{1,2}\b", norm)
            or re.search(r"(?:thang\s*|(?<![a-z0-9])t)\d{1,2}\b", norm)
            or any(k in norm for k in ("hom nay", "hom qua", "tuan nay", "tuan truoc", "thang nay", "thang truoc"))
        )
        has_hr_presence_cue = (
            any(k in norm for k in ("nhan vien", "nhan su", "bao nhieu nguoi", "gom nhung ai", "co mat", "vang mat", "ai vang", "ai nghi", "khong di lam", "di lam", "di tre", "ve som", "tang ca", "overtime", "van tay", "cham cong"))
            or bool(re.search(r"\b(?:di la|ot)\b", norm))
        )
        explicit_sop_cue = (
            any(
                k in norm
                for k in (
                    "quy trinh", "sop", "noi quy", "an toan", "pccc", "fifo", "fefo", "co/cq", "co cq", "lech ton",
                    "huong dan", "thao tac", "tai lieu", "mo ta cong viec", "chuc nang nhiem vu", "so do to chuc",
                    "migo", "me23n", "vl06o", "vl02n", "mb23", "mb25", "mb52", "mmbe", "tcode", "t-code",
                    "inbound delivery", "outbound delivery", "reservation", "transfer posting", "movement type",
                    "goods issue", "goods receipt", "po dau", "ref doc", "action a0", "xuat ban noi bo", "sap mm",
                )
            )
            or bool(re.search(r"\b(jd|sow|mvt|oc|iso|a07|r09|643|671|tran do)\b", norm))
            or bool(re.search(r"\bpo\s*(41|42|45)\b", norm))
        )
        is_doc_pdf_q = "pdf" in norm and any(
            k in norm for k in ("huong dan", "noi dung", "muc nao", "tom tat", "sap", "thao tac", "quy trinh", "co nhung", "doc file pdf", "tai lieu pdf", "chuyen kho")
        )
        doc_usage_cue = any(k in norm for k in ("dung de lam gi", "dung lam gi", "la gi", "huong dan", "cach", "chuc nang", "y nghia", "thao tac", "quy trinh"))
        is_doc_intent = (
            (matched_doc and not (has_date_or_month or has_hr_presence_cue))
            or is_doc_pdf_q
            or explicit_sop_cue
            or (doc_usage_cue and any(k in norm for k in ("zmm07", "mb51")))
        )

        is_vtp_alloc_intent = any(k in norm for k in ("cap moi", "cap doi", "cap tham nien", "reason for movement"))
        is_gas_debt_intent = any(k in norm for k in ("cong no", "vo khi", "no vo", "ferroline")) and any(
            k in norm for k in ("khi", "vo", "argon", "co2", "c02", "oxy", "gas", "nito", "ferroline", "cong no")
        )
        is_hr_attendance_intent = (
            has_hr_presence_cue
            or any(k in norm for k in (
                "diem danh", "diem danh sang", "bao cao di lam", "bao cao sang", "lam thay", "ho tro", "ai ho tro", "ai lam thay",
                "ly do nghi", "nghi vi", "nghi ly do", "sao nghi", "nghi lam",
                "lam viec gi", "hom nay lam gi", "lam gi", "nghi may ngay", "ngi may ngay",
                "co ngi", "ngi khong", "co di lam", "soan cap", "don ve sinh", "lai xe nang",
                "lam them gio", "quet the", "check in", "check out", "checkin", "checkout", "nghi phep",
                "ke hoach tuan", "ke hoach cong viec", "ke hoach lam viec", "bao cao tuan", "tuan nay lam gi", "lam gi tuan nay",
                "co lich gi", "lich tuan", "lich lam viec", "may anh em", "bao nhieu anh em",
            ))
            or ("ke hoach" in norm and not any(k in norm for k in ("giao hang", "ke hoach nhap", "ke hoach xuat", "nhap hang", "xuat hang")))
        )

        # Xu hướng / báo cáo theo kỳ (tháng, tuần, N ngày, từ ngày..đến ngày) -> tổng hợp đủ CẢ 3 KHO
        # KHÔNG chiếm quyền các câu hỏi chuyên biệt (VTP cấp phát, Công nợ vỏ khí, Tăng ca/Vân tay/Nghỉ phép/BC Công nhân, Tài liệu SOP)
        period = self._parse_period(norm)
        period_intent = (
            any(k in norm for k in ("xu huong", "bien dong", "nhap xuat", "xuat nhap", "bao cao", "tong hop", "tinh hinh", "nhap", "xuat"))
            or bool(re.search(r"\bnx\b", norm))
        )
        _pkl_raw_mat_guard = (
            bool(re.search(r"\b(1[0123456]\d{6}|2[123]\d{6}|49\d{8}|17\d{8}|son|thinner|khi|argon|co2|oxy|dau|nhot|vtp|bhld|zmm07|mb51)\b", norm))
            or any(k in norm for k in (
                "dung moi", "day han", "que han", "thep tam", "thep ong", "thep hinh", "bulong", "bu long",
                "gang tay", "ton kho", "nhap kho", "kho cam ly", "kho vtp", "kho thep", "kho khi", "vo khi",
            ))
        )
        _pkl_short_proj_hit = bool(
            re.search(
                r"\b(?:apec\s*s2|apec\s*s3|apecs3|khu\s*s3|s2|s3|svd hung vuong|san van dong hung vuong|hung vuong|san bay phu quoc|ga t2|phu quoc|nui chua chan|cau di bo|song sai gon|nui tuyet|cau co may|bison|rmg|shiplift|facade|mombasa|pomina|cau so 1|cau vuot bien|can gio|truong sa|kingpost|cao toc vin)\b",
                norm,
            )
        )
        _pkl_export_progress_cue = any(
            k in norm
            for k in (
                "xuat duoc", "xuat bao nhieu", "xuat may", "da xuat", "xuat roi", "xuat chua",
                "con bao nhieu", "con lai bao nhieu", "xuat hang", "hang xuat", "hang da xuat", "tinh hinh xuat", "xuat cua",
            )
        )
        xhtp_slip_m = re.search(r"\b(2[567]\d{2,3}p\d{4,6}|vtpx\d{2}/\d{2}-\d{3}|ah\d{2}[a-z0-9/\-]{2,12})\b", norm)
        _has_ck_not_plate = any(k in norm for k in ("cau kien", "ma hang")) and not any(k in norm for k in ("so xe", "bien so", "xe "))
        xhtp_plate_m = None if _has_ck_not_plate else re.search(r"\b(\d{2}[a-z]{1,2}[- ]?\d{4,5}|sg[- ]?\d{4,5})\b", norm)
        is_xhtp_driver_q = any(k in norm for k in ("tai xe", "lai xe", "bac tai"))
        xhtp_ck_m = None
        if not xhtp_slip_m and not xhtp_plate_m and not _pkl_raw_mat_guard:
            for _m_ck_cand in re.finditer(r"\b([a-z0-9]{2,8}-[a-z0-9]{2,10}(?:-[a-z0-9]{1,8})?|[a-z]{1,4}\d+x\d+(?:x\d+)?)\b", norm):
                _ck_raw = _m_ck_cand.group(1)
                if (
                    re.search(r"[a-z]", _ck_raw)
                    and re.search(r"\d", _ck_raw)
                    and not re.match(r"^(?:lxk|sl|pnk|pxk|pdk|10[567]\d{2}|sg)-", _ck_raw)
                    and any(k in norm for k in ("ma ", "cau kien", "xuat", "xe nao", "ngay nao", "phieu nao", "link anh"))
                ):
                    xhtp_ck_m = _m_ck_cand
                    break
        is_xhtp_explicit = (
            not is_doc_intent
            and (
                bool(xhtp_slip_m or xhtp_plate_m or is_xhtp_driver_q or xhtp_ck_m)
                or any(k in norm for k in (
                    "xuat hang thanh pham", "xuat thanh pham", "bao cao xuat hang", "tien do xuat hang",
                    "xuat hang cac du an", "xuat hang tat ca", "xuat hang toan bo",
                    "nhung xe nao", "xe nao cho", "xuat xe nao", "chuyen xe", "so xe", "bien so",
                    "giao may xe", "may xe", "giao bao nhieu xe", "cho hang",
                    "link anh phieu", "anh phieu xuat",
                ))
                or ("xuat hang" in norm and has_date_or_month and not _pkl_raw_mat_guard)
            )
        )
        _pkl_explicit_only = (
            bool(re.search(r"\b(?:pkl|lxk[-_ ]?vt\d{2}/\d{2}-\d{3}|10[567]\d{2}-\d{3}|tctn\.[a-z0-9.]+)\b", norm))
            or any(k in norm for k in (
                "packing list", "danh muc pkl", "lenh xuat", "ma cau kien", "cau kien",
                "kl rieng", "khoi luong rieng", "sl can xuat", "so luong can xuat",
                "xuat thuc te", "sl xuat thuc te", "tien do xuat hang", "bao cao xuat hang",
                "xuat hang du an", "xuat hang cong trinh", "xuat hang di",
                "check xuat hang", "kiem tra xuat hang", "xuat cau kien",
                "chua xuat du", "dang xuat do", "xuat vuot",
            ))
        )
        _has_hang_proj_pattern = bool(
            re.search(r"\b(?:hang|du an|cong trinh)\s+[a-z0-9][a-z0-9\s\-]{1,35}?\s+(?:xuat|da xuat|con bao nhieu|con lai)\b", norm)
            or re.search(r"\b(?:hang xuat|xuat hang|hang da xuat|tinh hinh xuat)\s+(?:cua\s+|cho\s+)?[a-z0-9]{2,}", norm)
        )
        _is_bare_short_proj_q = (
            not is_doc_intent
            and not _pkl_raw_mat_guard
            and not is_hr_attendance_intent
            and not is_gas_debt_intent
            and "ton" not in norm.replace("tong", "")
            and not any(k in norm for k in ("no phieu", "con no", "pr", "keo po"))
            and len(norm.split()) <= 5
            and _pkl_short_proj_hit
        )
        _is_multi_domain_proj_export = (
            not is_doc_intent
            and not _pkl_raw_mat_guard
            and not _pkl_explicit_only
            and not is_xhtp_explicit
            and ((_pkl_export_progress_cue and (_pkl_short_proj_hit or _has_hang_proj_pattern)) or _is_bare_short_proj_q)
        )
        is_pkl_early = (
            not is_doc_intent
            and (
                is_xhtp_explicit
                or _pkl_explicit_only
                or ("xuat duoc" in norm and any(k in norm for k in ("du an", "cong trinh", "tan", "kg", "cau kien")))
                or _is_multi_domain_proj_export
            )
        )
        is_steel_debt_early = (
            not is_doc_intent
            and not is_gas_debt_intent
            and not is_pkl_early
            and (
                any(k in norm for k in ("no phieu", "con no", "phieu thep", "chua cap", "tien do cap", "cap du chua", "da cap bao nhieu", "tiendo_db", "cap thieu", "thieu thep", "thieu may tam", "thieu may cay"))
                or ("con thieu" in norm and any(k in norm for k in ("phieu", "thep", "tam", "cay", "lenh")))
            )
        )
        is_pr_early = not is_doc_intent and (bool(re.search(r"\b(?:pr|17\d{8})\b", norm)) or any(k in norm for k in ("theo doi pr", "so pr", "de nghi mua", "keo po", "chua po")))
        if period and period_intent and "ton kho" not in norm and not (is_vtp_alloc_intent or is_gas_debt_intent or is_hr_attendance_intent or is_doc_intent or is_steel_debt_early or is_pr_early or is_pkl_early):
            m_code_p = re.search(r"\b((?!20[12]\d[01]\d[0-3]\d)[1-9]\d{7})\b", norm)
            kw_p = m_code_p.group(1) if m_code_p else self._clean_keyword(
                re.sub(
                    r"(tu\s*(?:ngay\s*)?\d{1,2}[./-]\d{1,2}(?:[./-](?:20\d{2}|\d{2}))?\s*(?:den|toi|-)\s*(?:ngay\s*)?\d{1,2}[./-]\d{1,2}(?:[./-](?:20\d{2}|\d{2}))?|(?:thang\s*|(?<![a-z0-9])t)\d{1,2}(?:\s*(?:[/-]|nam\s*)(?:20\d{2}|\d{2}))?|\d{1,3}\s*ngay\s*(?:qua|gan day|vua qua|gan nhat)|\bnx\b)",
                    " ",
                    norm,
                )
            )
            args_p = {"date_from": period[0], "date_to": period[1], "keyword": kw_p}
            res_p, brief_p = self._execute_tool("summarize_by_period", args_p)
            tr_p = {"tool": "summarize_by_period", "label": TOOL_LABELS_VN["summarize_by_period"], "arguments": args_p, "summary": f"⚡ {brief_p}"}
            return (
                f"[DỮ LIỆU ĐÃ TRÍCH XUẤT TỨC THÌ TỪ HỆ THỐNG]\n[Xu hướng Nhập/Xuất theo kỳ trên TẤT CẢ các kho — phải trình bày ĐỦ từng kho có trong dữ liệu]:\n{self._dump_compact(res_p, max_list=20)}\n\n[CÂU HỎI CỦA NGƯỜI DÙNG]\n{message}",
                [tr_p],
            )

        # Tổng nhập / xuất của 1 vật tư (KHÔNG áp dụng khi hỏi tài liệu/SOP/bao nhiêu bước, theo dự án / công trình / top, VTP cấp phát, hoặc HR/OT)
        tx_words = ("xuat", "nhap", "giao dich", "cap phat")
        agg_words = ("tong", "bao nhieu", "so luong", "thong ke")
        is_project_or_top = any(k in norm for k in ("du an", "cong trinh", "top ", "nhieu nhat", "it nhat", "bao nhieu buoc", "may buoc"))
        if (
            not is_doc_intent
            and not is_vtp_alloc_intent
            and not is_gas_debt_intent
            and not is_hr_attendance_intent
            and not is_project_or_top
            and not is_pkl_early
            and not is_pr_early
            and not is_steel_debt_early
            and any(w in norm for w in tx_words)
            and any(w in norm for w in agg_words)
            and "ton" not in norm.replace("tong", "")
        ):
            m_code = re.search(r"\b((?!20[12]\d[01]\d[0-3]\d)[1-9]\d{7})\b", norm)
            m_month = re.search(r"thang\s*(\d{1,2})", norm)
            m_year = re.search(r"\b(20\d{2})\b", norm)
            kw = m_code.group(1) if m_code else re.sub(
                r"\b(tong|so luong|bao nhieu|thong ke|xuat|nhap|kho|cua|ma|vat tu|trong|thang\s*\d{1,2}|nam|20\d{2}|da|la|cho toi|xem|tra cuu|giao dich|cap phat|lan)\b",
                " ",
                norm,
            )
            kw = re.sub(r"\s+", " ", kw).strip()
            if kw:
                month = int(m_month.group(1)) if m_month else None
                year = int(m_year.group(1)) if m_year else (dt.date.today().year if month else None)
                args = {"material_keyword": kw, "month": month, "year": year}
                res, brief = self._execute_tool("summarize_transactions", args)
                if res.get("theo_kho"):
                    tr = {"tool": "summarize_transactions", "label": TOOL_LABELS_VN["summarize_transactions"], "arguments": args, "summary": f"⚡ {brief}"}
                    return (
                        f"[DỮ LIỆU ĐÃ TRÍCH XUẤT TỨC THÌ TỪ HỆ THỐNG]\n[Tổng hợp Nhập/Xuất]:\n{self._dump_compact(res)}\n\n[CÂU HỎI CỦA NGƯỜI DÙNG]\n{message}",
                        [tr],
                    )
        is_hr_headcount_q = any(k in norm for k in ("phong kho", "nhan su", "nhan vien", "may anh em", "bao nhieu nguoi", "bao nhieu anh em"))
        if not is_doc_intent and not is_hr_headcount_q and (any(k in norm for k in ("tinh tong", "thong ke theo", "nhom theo", "top ", "so sanh", "tong so luong", "tong sl", "tong khoi luong", "bao nhieu lan", "trung binh")) or re.search(r"\btong cong\b(?!\s+no)", norm)):
            return "", []

        blocks: list[str] = []
        traces: list[dict[str, Any]] = []
        is_timeline_intent = (
            not is_doc_intent
            and any(k in norm for k in ("truy xuat", "nguon goc", "vong doi", "timeline", "lich su lo", "lo nay nhap xuat", "tu luc nhap den gio"))
        )
        if is_timeline_intent and hasattr(self.data_engine, "get_material_timeline"):
            m_tl_code = re.search(r"\b((?!20[12]\d[01]\d[0-3]\d)[1-9]\d{7})\b", norm)
            tl_code = m_tl_code.group(1) if m_tl_code else ""
            tl_batch = ""
            m_tl_batch = re.search(r"\b(?:lo|batch)\s+([a-z0-9][a-z0-9\-./+]{1,24})\b", norm)
            if m_tl_batch:
                cand_b = m_tl_batch.group(1).strip()
                if cand_b not in ("hang", "nay", "do", "nao", "cua", "ma", "vat", "tu", "du", "an", "kho"):
                    tl_batch = cand_b.upper()
            if not tl_batch:
                # Bắt mã lô đặc trưng (chứa số + chữ hoặc dấu gạch/x, VD: FC-HYD15, 2.5X12CN, 3.2X12CN)
                for m_tok in re.finditer(r"\b([a-z0-9][a-z0-9\-./+]{2,20})\b", norm):
                    tok_u = m_tok.group(1).upper()
                    if tok_u == tl_code:
                        continue
                    if re.search(r"[A-Z]", tok_u) and re.search(r"\d", tok_u) and not re.fullmatch(r"T\d{1,2}", tok_u):
                        tl_batch = tok_u
                        break
            tl_proj = ""
            m_tl_proj = re.search(r"\b(?:du an|cong trinh)\s+([a-z0-9\s\-]{2,30}?)(?:\s+(?:la|co|ton|nhap|xuat|tu|den|lo|batch|ma)\b|$)", norm)
            if m_tl_proj:
                tl_proj = m_tl_proj.group(1).strip()
            tl_query = tl_code or tl_batch or self._clean_keyword(
                re.sub(r"\b(truy xuat|nguon goc|vong doi|timeline|lich su|lo hang|tu luc nhap den gio)\b", " ", norm)
            )
            if tl_query or tl_batch:
                tl_args = {"query": tl_query or tl_batch, "batch": tl_batch, "project": tl_proj, "limit": 120}
                tl_res, tl_brief = self._execute_tool("get_material_timeline", tl_args)
                if tl_res.get("found"):
                    tr_tl = {
                        "tool": "get_material_timeline",
                        "label": TOOL_LABELS_VN["get_material_timeline"],
                        "arguments": tl_args,
                        "summary": f"⚡ {tl_brief}",
                    }
                    return (
                        f"[DỮ LIỆU ĐÃ TRÍCH XUẤT TỨC THÌ TỪ HỆ THỐNG]\n"
                        f"[Truy xuất Nguồn gốc & Vòng đời Lô hàng (`get_material_timeline` — gồm Tồn hiện tại ZMM07, Lịch sử Nhập/Xuất MB51 theo thứ tự thời gian & Kế hoạch giao hàng)]:\n"
                        f"{self._dump_compact(tl_res, max_list=40)}\n\n"
                        f"[CÂU HỎI CỦA NGƯỜI DÙNG]\n{message}",
                        [tr_tl],
                    )

        is_tx_intent = (
            any(
                k in norm
                for k in ("xuat kho", "nhap kho", "nhap xuat", "xuat nhap", "da xuat", "da nhap", "giao dich", "lich su", "mb51", "z93", "cap phat", "chuyen du an", "phieu xuat", "phieu nhap")
            )
            or (
                any(k in norm for k in ("xuat cho", "xuat ra", "xuat duoc", "xuat bao nhieu"))
                and "ton" not in norm.replace("tong", "")
            )
            or bool(re.search(r"\bnx\b", norm))
        )

        # 0. Tra cứu Hình ảnh & Chứng từ PDF (Google Drive links — bỏ qua nếu đang hỏi nội dung tài liệu PDF hướng dẫn hoặc phiếu xuất hàng thành phẩm)
        if not is_doc_pdf_q and not is_xhtp_explicit and any(k in norm for k in ("hinh anh", "link anh", "file anh", "pdf", "chung tu anh", "anh du an")):
            kw_img = re.sub(
                r"\b(tim|tra|cuu|xem|lay|cho|toi|hinh|anh|link|file|pdf|chung|tu|du|an|trong|kho|kem|duong|dan|danh|sach|cua|ngay)\b",
                " ",
                norm,
            )
            kw_img = re.sub(r"[\s\-_]+", " ", kw_img).strip()
            res, brief = self._execute_tool("search_images_and_pdfs", {"keyword": kw_img, "limit": 20})
            traces.append({"tool": "search_images_and_pdfs", "label": TOOL_LABELS_VN["search_images_and_pdfs"], "arguments": {"keyword": kw_img}, "summary": f"⚡ {brief}"})
            blocks.append(f"[Danh sách Hình ảnh & Chứng từ PDF (hãy hiển thị link Markdown bấm được)]:\n{self._dump_compact(res)}")

        # 0a-tp. Báo cáo Xuất Hàng Thành Phẩm NMVT (View #11 v_xuat_hang_tp — 6,256+ dòng, 15 dự án, 100% có link ảnh Drive)
        # Hỗ trợ cả Kiểu 1 (Báo cáo Đa miền 4 bảng theo dự án) và Kiểu 2 (Số phiếu / Số xe / Tài xế / Ngày-Tháng / Mã cấu kiện / Toàn bộ 15 dự án)
        has_xhtp_view = self._has_sqlite_object("v_xuat_hang_tp")
        if has_xhtp_view and is_pkl_early and not re.search(r"\b(?:pkl|lxk[-_ ]?vt\d{2}/\d{2}-\d{3}|10[567]\d{2}-\d{3}|tctn\.[a-z0-9.]+)\b", norm):
            try:
                def _match_xhtp_proj_list(cand: str, pool: list[str]) -> list[str]:
                    c_clean = re.sub(r"\s+", " ", cand).strip()
                    if not c_clean:
                        return []
                    # Chuẩn hóa tên rút gọn / viết tắt phổ biến (VD: "sân vận động hùng vương" -> "hung vuong" khớp "DG SVĐ HÙNG VƯƠNG")
                    c_clean = re.sub(r"\b(?:san van dong|svd)\s+", "", c_clean).strip()
                    c_ns = re.sub(r"\s+", "", c_clean)
                    c_words = [w for w in re.split(r"[\s/\-_()]+", c_clean) if len(w) >= 2]
                    hits: list[str] = []
                    for pj in pool:
                        pj_n = strip_accents(pj)
                        pj_ns = re.sub(r"\s+", "", pj_n)
                        if len(c_clean) <= 3:
                            if re.search(rf"\b{re.escape(c_clean)}\b", pj_n) or (c_clean == "s3" and "apecs3" in pj_ns):
                                hits.append(pj)
                        elif (
                            (c_clean in pj_n)
                            or (len(c_ns) >= 4 and c_ns in pj_ns)
                            or (len(c_words) >= 2 and all(w in pj_n for w in c_words))
                        ):
                            hits.append(pj)
                    if not hits and c_words:
                        long_cw = [w for w in c_words if len(w) >= 4 and not w.isdigit()]
                        if long_cw:
                            for pj in pool:
                                pj_tokens = [t for t in re.split(r"[\s/\-_()]+", strip_accents(pj)) if len(t) >= 4 and not t.isdigit()]
                                if pj_tokens and all(
                                    any(difflib.SequenceMatcher(None, cw, pt).ratio() >= 0.78 for pt in pj_tokens)
                                    for cw in long_cw
                                ):
                                    hits.append(pj)
                    return hits

                where_tp: list[str] = ["1=1"]
                tp_desc: list[str] = []
                tp_is_specific = False

                # 1) Số phiếu (25080P00506, 26024P00054, VTPX12/26-036...)
                if xhtp_slip_m:
                    slip_v = xhtp_slip_m.group(1).upper().replace(" ", "")
                    where_tp.append(f"UPPER(REPLACE(so_phieu, ' ', '')) LIKE '%{slip_v}%'")
                    tp_desc.append(f"số phiếu {slip_v}")
                    tp_is_specific = True

                # 2) Biển số xe (50H-29130, 63H-02910, SG-6866...)
                if xhtp_plate_m:
                    plate_clean = re.sub(r"[\s\-]+", "", xhtp_plate_m.group(1).upper())
                    where_tp.append(f"UPPER(REPLACE(REPLACE(so_xe, '-', ''), ' ', '')) LIKE '%{plate_clean}%'")
                    tp_desc.append(f"số xe {xhtp_plate_m.group(1).upper()}")
                    tp_is_specific = True

                # 3) Tài xế
                matched_driver = ""
                if is_xhtp_driver_q:
                    drv_res = self.data_engine.execute_readonly_sql(
                        "SELECT DISTINCT tai_xe FROM v_xuat_hang_tp WHERE TRIM(COALESCE(tai_xe,'')) != ''"
                    )
                    for dr in drv_res.get("rows", []):
                        raw_d = str(dr.get("tai_xe") or "").strip()
                        d_n = strip_accents(raw_d)
                        d_parts = d_n.split()
                        tail2 = " ".join(d_parts[-2:]) if len(d_parts) >= 2 else d_n
                        if (len(d_n) >= 4 and d_n in norm) or (len(tail2) >= 5 and tail2 in norm):
                            matched_driver = raw_d
                            break
                    if matched_driver:
                        where_tp.append(f"vn_norm(tai_xe) LIKE '%{strip_accents(matched_driver).replace(chr(39), chr(39)*2)}%'")
                        tp_desc.append(f"tài xế {matched_driver}")
                        tp_is_specific = True

                # 4) Mã cấu kiện / Mã hàng (Z324-TS106, 18BO-1004...)
                tp_ck_code = ""
                if xhtp_ck_m:
                    tp_ck_code = xhtp_ck_m.group(1).upper()
                    where_tp.append(f"UPPER(ma_hang) LIKE '%{tp_ck_code}%'")
                    tp_desc.append(f"mã hàng {tp_ck_code}")
                    tp_is_specific = True

                # 5) Lọc ngày / tháng xuất
                tp_date_clause = ""
                tp_date_fallback = ""
                m_dmy_tp = re.search(r"\b(\d{1,2})[./-](\d{1,2})(?:[./-](20\d{2}|\d{2}))?\b", norm)
                if m_dmy_tp and not xhtp_slip_m:
                    dd_t, mm_t = int(m_dmy_tp.group(1)), int(m_dmy_tp.group(2))
                    if 1 <= mm_t <= 12 and 1 <= dd_t <= 31:
                        if m_dmy_tp.group(3):
                            yr_r = int(m_dmy_tp.group(3))
                            yy_t = 2000 + yr_r if yr_r < 100 else yr_r
                            tp_date_clause = f"ngay_xuat = '{yy_t:04d}-{mm_t:02d}-{dd_t:02d}'"
                            tp_desc.append(f"ngày {dd_t:02d}/{mm_t:02d}/{yy_t}")
                        else:
                            yy_t = dt.date.today().year
                            tp_date_clause = f"ngay_xuat = '{yy_t:04d}-{mm_t:02d}-{dd_t:02d}'"
                            tp_date_fallback = f"ngay_xuat LIKE '%-{mm_t:02d}-{dd_t:02d}'"
                            tp_desc.append(f"ngày {dd_t:02d}/{mm_t:02d}")
                        tp_is_specific = True
                elif "hom qua" in norm:
                    d_iso = (dt.date.today() - dt.timedelta(days=1)).isoformat()
                    tp_date_clause = f"ngay_xuat = '{d_iso}'"
                    tp_desc.append(f"ngày {d_iso}")
                    tp_is_specific = True
                elif "hom nay" in norm:
                    d_iso = dt.date.today().isoformat()
                    tp_date_clause = f"ngay_xuat = '{d_iso}'"
                    tp_desc.append(f"ngày {d_iso}")
                    tp_is_specific = True
                elif self._extract_short_day_iso(norm):
                    d_iso = self._extract_short_day_iso(norm)
                    tp_date_clause = f"ngay_xuat = '{d_iso}'"
                    tp_date_fallback = f"ngay_xuat LIKE '%-{d_iso[-2:]}'"
                    tp_desc.append(f"ngày {d_iso}")
                    tp_is_specific = True
                else:
                    m_mo_tp = re.search(r"(?:thang\s*|(?<![a-z0-9])t)(\d{1,2})(?:\s*(?:[/-]|nam\s*)(20\d{2}|\d{2}))?\b", norm)
                    if m_mo_tp and 1 <= int(m_mo_tp.group(1)) <= 12:
                        mm_t = int(m_mo_tp.group(1))
                        if m_mo_tp.group(2):
                            yr_r = int(m_mo_tp.group(2))
                            yy_t = 2000 + yr_r if yr_r < 100 else yr_r
                            tp_date_clause = f"thang = '{yy_t:04d}-{mm_t:02d}'"
                            tp_desc.append(f"tháng {mm_t:02d}/{yy_t}")
                        else:
                            yy_t = dt.date.today().year
                            tp_date_clause = f"thang = '{yy_t:04d}-{mm_t:02d}'"
                            tp_date_fallback = f"thang LIKE '%-{mm_t:02d}'"
                            tp_desc.append(f"tháng {mm_t:02d}")
                        tp_is_specific = True
                    elif "thang nay" in norm:
                        td = dt.date.today()
                        tp_date_clause = f"thang = '{td.year:04d}-{td.month:02d}'"
                        tp_desc.append(f"tháng {td.month:02d}/{td.year}")
                        tp_is_specific = True
                    elif "thang truoc" in norm:
                        pm = dt.date.today().replace(day=1) - dt.timedelta(days=1)
                        tp_date_clause = f"thang = '{pm.year:04d}-{pm.month:02d}'"
                        tp_desc.append(f"tháng {pm.month:02d}/{pm.year}")
                        tp_is_specific = True

                # 6) Lọc dự án (15 dự án chuẩn + biến thể rút gọn)
                matched_tp_projs: list[str] = []
                cand_tp_pj = ""
                _tp_generic_cands = {
                    "cac du an", "tat ca du an", "tat ca cac du an", "toan bo du an", "toan bo cac du an",
                    "cac cong trinh", "du an", "cong trinh", "tat ca", "toan bo", "cac", "nhung", "thanh pham", "xuat", "xuat cua",
                }
                if not xhtp_slip_m and not xhtp_plate_m and not tp_ck_code:
                    norm_ns_tp = re.sub(r"\s+", "", norm)
                    tp_pj_res = self.data_engine.execute_readonly_sql(
                        "SELECT DISTINCT du_an FROM v_xuat_hang_tp WHERE TRIM(COALESCE(du_an,'')) != ''"
                    )
                    all_tp_projs = [str(r.get("du_an") or "").strip() for r in tp_pj_res.get("rows", [])]
                    m_pj_tp = re.search(
                        r"\b(?:du an|cong trinh|hang xuat cua|hang xuat|xuat cua|hang)\s+([a-z0-9\s\-_()/]{2,45}?)(?:\s+(?:trong|tai|o|cua|can xuat|xuat|con|tien do|bao nhieu|la|co|trang thai|chua|dang|nhung|gom|chi tiet|di|thang|ngay)\b|$)",
                        norm,
                    )
                    cand_tp_pj = re.sub(r"\b(?:thanh pham|trong|cua)\b", " ", m_pj_tp.group(1)).strip() if m_pj_tp else ""
                    cand_tp_pj = re.sub(r"\s+", " ", cand_tp_pj).strip()
                    if cand_tp_pj in _tp_generic_cands or cand_tp_pj.startswith("di "):
                        cand_tp_pj = ""
                    if cand_tp_pj and all_tp_projs:
                        matched_tp_projs = _match_xhtp_proj_list(cand_tp_pj, all_tp_projs)
                    if not matched_tp_projs:
                        first_tp_alias = ""
                        for alias in (
                            "apec s2", "apec s3", "apecs3", "khu s3", "svd hung vuong", "san van dong hung vuong", "hung vuong",
                            "facade", "ga t2", "san bay phu quoc", "phu quoc", "cau so 1", "cau vuot bien", "can gio",
                            "nui chua chan", "cau di bo", "nui tuyet", "shiplift", "kingpost", "cao toc vin", "pomina",
                            "bison", "mombasa", "cau co may", "s2", "s3",
                        ):
                            alias_hit = (
                                bool(re.search(rf"\b{re.escape(alias)}\b", norm))
                                if len(alias) <= 3
                                else (alias in norm or alias.replace(" ", "") in norm_ns_tp)
                            )
                            if alias_hit:
                                if not first_tp_alias:
                                    first_tp_alias = alias
                                matched_tp_projs = _match_xhtp_proj_list(alias, all_tp_projs)
                                if matched_tp_projs:
                                    cand_tp_pj = alias
                                    break
                        if not cand_tp_pj and first_tp_alias:
                            cand_tp_pj = first_tp_alias
                    if matched_tp_projs:
                        or_tp = " OR ".join(f"du_an = '{p.replace(chr(39), chr(39)*2)}'" for p in matched_tp_projs[:15])
                        where_tp.append(f"({or_tp})")
                        tp_desc.append(f"dự án '{cand_tp_pj}' ({len(matched_tp_projs)} tên khớp)")

                # Ghép điều kiện ngày/tháng với fallback tự động (VD: "ngày 24/12" hoặc "tháng 12" tự tìm đúng năm có dữ liệu!)
                where_tp_eff = list(where_tp)
                if tp_date_clause:
                    where_tp_eff.append(tp_date_clause)

                should_query_tp = not (
                    _is_multi_domain_proj_export and cand_tp_pj and not matched_tp_projs and not tp_is_specific
                )
                tp_kpi: dict[str, Any] = {"tong_dong": 0}
                w_tp_sql = " AND ".join(where_tp_eff)
                if should_query_tp:
                    tp_kpi_res = self.data_engine.execute_readonly_sql(
                        f"SELECT COUNT(*) AS tong_dong, COUNT(DISTINCT du_an) AS so_du_an, "
                        f"COUNT(DISTINCT so_phieu) AS so_phieu, COUNT(DISTINCT so_xe) AS so_xe_khac_nhau, "
                        f"ROUND(SUM(so_luong), 2) AS tong_sl, ROUND(SUM(tong_kl_kg), 2) AS tong_kl_kg, "
                        f"ROUND(SUM(tong_kl_kg) / 1000.0, 3) AS tong_kl_tan, "
                        f"MIN(ngay_xuat) AS tu_ngay, MAX(ngay_xuat) AS den_ngay "
                        f"FROM v_xuat_hang_tp WHERE {w_tp_sql}"
                    )
                    tp_kpi = (tp_kpi_res.get("rows") or [{}])[0]
                    if int(tp_kpi.get("tong_dong") or 0) == 0 and tp_date_fallback:
                        where_tp_eff = list(where_tp) + [tp_date_fallback]
                        w_tp_sql = " AND ".join(where_tp_eff)
                        tp_kpi_res = self.data_engine.execute_readonly_sql(
                            f"SELECT COUNT(*) AS tong_dong, COUNT(DISTINCT du_an) AS so_du_an, "
                            f"COUNT(DISTINCT so_phieu) AS so_phieu, COUNT(DISTINCT so_xe) AS so_xe_khac_nhau, "
                            f"ROUND(SUM(so_luong), 2) AS tong_sl, ROUND(SUM(tong_kl_kg), 2) AS tong_kl_kg, "
                            f"ROUND(SUM(tong_kl_kg) / 1000.0, 3) AS tong_kl_tan, "
                            f"MIN(ngay_xuat) AS tu_ngay, MAX(ngay_xuat) AS den_ngay "
                            f"FROM v_xuat_hang_tp WHERE {w_tp_sql}"
                        )
                        tp_kpi = (tp_kpi_res.get("rows") or [{}])[0]

                has_tp_rows = int(tp_kpi.get("tong_dong") or 0) > 0
                tp_payload: dict[str, Any] = {
                    "bo_loc": ", ".join(tp_desc) or (f"dự án '{cand_tp_pj}'" if cand_tp_pj else "Toàn bộ Báo cáo Xuất Hàng Thành Phẩm (15 dự án)"),
                    "tong_kpi": tp_kpi,
                }
                tr_tp: dict[str, Any] | None = None
                if has_tp_rows:
                    if xhtp_slip_m or tp_ck_code:
                        det_tp = self.data_engine.execute_readonly_sql(
                            f"SELECT ngay_xuat, so_phieu, du_an, ben_giao, noi_nhan, tai_xe, so_xe, loai_hinh, "
                            f"ma_hang, quy_cach, chieu_dai_mm, dvt, so_luong, kl_don_vi_kg, tong_kl_kg, hang_muc, ghi_chu, link_anh_drive "
                            f"FROM v_xuat_hang_tp WHERE {w_tp_sql} ORDER BY ngay_xuat DESC, so_phieu, ma_hang LIMIT 60"
                        )
                        tp_payload["chi_tiet_phieu_va_cau_kien"] = det_tp.get("rows", [])
                    elif xhtp_plate_m or matched_driver or tp_date_clause:
                        phieu_tp = self.data_engine.execute_readonly_sql(
                            f"SELECT ngay_xuat, so_phieu, du_an, noi_nhan, tai_xe, so_xe, loai_hinh, "
                            f"COUNT(*) AS so_dong, ROUND(SUM(so_luong), 2) AS tong_sl, "
                            f"ROUND(SUM(tong_kl_kg), 2) AS tong_kl_kg, ROUND(SUM(tong_kl_kg)/1000.0, 3) AS tong_kl_tan, "
                            f"MAX(link_anh_drive) AS link_anh_drive "
                            f"FROM v_xuat_hang_tp WHERE {w_tp_sql} "
                            f"GROUP BY ngay_xuat, so_phieu, du_an, noi_nhan, tai_xe, so_xe, loai_hinh "
                            f"ORDER BY ngay_xuat DESC, tong_kl_kg DESC LIMIT 45"
                        )
                        pj_tp = self.data_engine.execute_readonly_sql(
                            f"SELECT du_an, COUNT(DISTINCT so_phieu) AS so_phieu, COUNT(DISTINCT so_xe) AS so_xe, "
                            f"ROUND(SUM(so_luong), 2) AS tong_sl, ROUND(SUM(tong_kl_kg), 2) AS tong_kl_kg, "
                            f"ROUND(SUM(tong_kl_kg)/1000.0, 3) AS tong_kl_tan "
                            f"FROM v_xuat_hang_tp WHERE {w_tp_sql} GROUP BY du_an ORDER BY tong_kl_kg DESC LIMIT 25"
                        )
                        tp_payload["tong_hop_theo_du_an"] = pj_tp.get("rows", [])
                        tp_payload["danh_sach_phieu_va_chuyen_xe"] = phieu_tp.get("rows", [])
                    elif matched_tp_projs:
                        pj_tp = self.data_engine.execute_readonly_sql(
                            f"SELECT du_an, ma_du_an, COUNT(*) AS so_dong, COUNT(DISTINCT so_phieu) AS so_phieu, "
                            f"COUNT(DISTINCT so_xe) AS so_xe, ROUND(SUM(so_luong), 2) AS tong_sl, "
                            f"ROUND(SUM(tong_kl_kg), 2) AS tong_kl_kg, ROUND(SUM(tong_kl_kg)/1000.0, 3) AS tong_kl_tan, "
                            f"MIN(ngay_xuat) AS tu_ngay, MAX(ngay_xuat) AS den_ngay "
                            f"FROM v_xuat_hang_tp WHERE {w_tp_sql} GROUP BY du_an, ma_du_an ORDER BY tong_kl_kg DESC"
                        )
                        hm_tp = self.data_engine.execute_readonly_sql(
                            f"SELECT du_an, hang_muc, COUNT(DISTINCT so_phieu) AS so_phieu, ROUND(SUM(so_luong), 2) AS tong_sl, "
                            f"ROUND(SUM(tong_kl_kg), 2) AS tong_kl_kg, ROUND(SUM(tong_kl_kg)/1000.0, 3) AS tong_kl_tan "
                            f"FROM v_xuat_hang_tp WHERE {w_tp_sql} GROUP BY du_an, hang_muc ORDER BY tong_kl_kg DESC LIMIT 25"
                        )
                        mo_tp = self.data_engine.execute_readonly_sql(
                            f"SELECT thang, COUNT(DISTINCT so_phieu) AS so_phieu, ROUND(SUM(so_luong), 2) AS tong_sl, "
                            f"ROUND(SUM(tong_kl_kg)/1000.0, 3) AS tong_kl_tan "
                            f"FROM v_xuat_hang_tp WHERE {w_tp_sql} GROUP BY thang ORDER BY thang DESC LIMIT 12"
                        )
                        sample_ph = self.data_engine.execute_readonly_sql(
                            f"SELECT ngay_xuat, so_phieu, tai_xe, so_xe, noi_nhan, ROUND(SUM(so_luong), 2) AS tong_sl, "
                            f"ROUND(SUM(tong_kl_kg)/1000.0, 3) AS tong_kl_tan, MAX(link_anh_drive) AS link_anh_drive "
                            f"FROM v_xuat_hang_tp WHERE {w_tp_sql} GROUP BY ngay_xuat, so_phieu, tai_xe, so_xe, noi_nhan "
                            f"ORDER BY ngay_xuat DESC, so_phieu DESC LIMIT 10"
                        )
                        tp_payload["tong_hop_theo_du_an"] = pj_tp.get("rows", [])
                        tp_payload["tong_hop_theo_hang_muc"] = hm_tp.get("rows", [])
                        tp_payload["tong_hop_theo_thang"] = mo_tp.get("rows", [])
                        tp_payload["phieu_xuat_gan_nhat_kem_link_anh"] = sample_ph.get("rows", [])
                    else:
                        all_tp = self.data_engine.execute_readonly_sql(
                            f"SELECT du_an, ma_du_an, COUNT(*) AS so_dong, COUNT(DISTINCT so_phieu) AS so_phieu, "
                            f"COUNT(DISTINCT so_xe) AS so_xe, ROUND(SUM(so_luong), 2) AS tong_sl, "
                            f"ROUND(SUM(tong_kl_kg), 2) AS tong_kl_kg, ROUND(SUM(tong_kl_kg)/1000.0, 3) AS tong_kl_tan, "
                            f"MIN(ngay_xuat) AS tu_ngay, MAX(ngay_xuat) AS den_ngay "
                            f"FROM v_xuat_hang_tp WHERE {w_tp_sql} GROUP BY du_an, ma_du_an ORDER BY tong_kl_kg DESC LIMIT 30"
                        )
                        mo_all = self.data_engine.execute_readonly_sql(
                            f"SELECT thang, COUNT(DISTINCT so_phieu) AS so_phieu, ROUND(SUM(so_luong), 2) AS tong_sl, "
                            f"ROUND(SUM(tong_kl_kg)/1000.0, 3) AS tong_kl_tan "
                            f"FROM v_xuat_hang_tp WHERE {w_tp_sql} GROUP BY thang ORDER BY thang DESC LIMIT 12"
                        )
                        tp_payload["tong_hop_toan_bo_du_an"] = all_tp.get("rows", [])
                        tp_payload["tong_hop_theo_thang"] = mo_all.get("rows", [])

                    tr_tp = {
                        "tool": "execute_readonly_sql",
                        "label": "🚢 Tra cứu Báo cáo Xuất Hàng Thành Phẩm (v_xuat_hang_tp)",
                        "arguments": {"view": "v_xuat_hang_tp", "filter": tp_payload["bo_loc"]},
                        "summary": f"⚡ Xuất hàng TP ({tp_payload['bo_loc']}): {tp_kpi.get('so_phieu', 0):,} phiếu / {tp_kpi.get('tong_dong', 0):,} dòng / {tp_kpi.get('tong_kl_tan', 0):,.2f} tấn",
                    }

                # Kiểu 1: Báo cáo Xuất hàng Đa miền 4 bảng khi hỏi tổng thể 1 dự án (VD: "hàng S2 xuất được bao nhiêu", "hàng xuất của S2", "hàng Hùng Vương xuất bao nhiêu")
                if _is_multi_domain_proj_export and cand_tp_pj and self._has_sqlite_object("v_giao_dich"):
                    tx_projs_res = self.data_engine.execute_readonly_sql(
                        "SELECT DISTINCT du_an FROM v_giao_dich WHERE is_main = 1 AND loai_gd = 'XUAT' AND TRIM(COALESCE(du_an,'')) != ''"
                    )
                    all_tx_projs = [str(r.get("du_an") or "").strip() for r in tx_projs_res.get("rows", [])]
                    matched_tx_projs = _match_xhtp_proj_list(cand_tp_pj, all_tx_projs)
                    multi_tx_tp: dict[str, Any] = {
                        "du_an_khop_kho_vat_tu": matched_tx_projs[:15],
                        "kho_thep": {"tong_hop": [], "chi_tiet_top": []},
                        "kho_son_khi_dau_vlh": {"tong_hop": [], "chi_tiet_top": []},
                        "kho_vtp": {"tong_hop": [], "chi_tiet_top": []},
                    }
                    if matched_tx_projs:
                        or_tx = " OR ".join(f"du_an = '{p.replace(chr(39), chr(39)*2)}'" for p in matched_tx_projs[:20])
                        for kho_name, key_out, lim_top in (
                            ("Kho Thép", "kho_thep", 15),
                            ("Kho Khí Dầu VLH", "kho_son_khi_dau_vlh", 15),
                            ("Kho VTP", "kho_vtp", 10),
                        ):
                            s_res = self.data_engine.execute_readonly_sql(
                                f"SELECT dvt, COUNT(*) AS so_luot, ROUND(SUM(ABS(so_luong)), 2) AS tong_xuat "
                                f"FROM v_giao_dich WHERE is_main = 1 AND loai_gd = 'XUAT' AND kho = '{kho_name}' AND ({or_tx}) "
                                f"GROUP BY dvt ORDER BY tong_xuat DESC"
                            )
                            d_res = self.data_engine.execute_readonly_sql(
                                f"SELECT ma_vt, ten_vt, dvt, COUNT(*) AS so_luot, ROUND(SUM(ABS(so_luong)), 2) AS tong_xuat "
                                f"FROM v_giao_dich WHERE is_main = 1 AND loai_gd = 'XUAT' AND kho = '{kho_name}' AND ({or_tx}) "
                                f"GROUP BY ma_vt, ten_vt, dvt ORDER BY tong_xuat DESC LIMIT {lim_top}"
                            )
                            multi_tx_tp[key_out] = {
                                "tong_hop": s_res.get("rows", []),
                                "chi_tiet_top": d_res.get("rows", []),
                            }
                    if has_tp_rows or matched_tx_projs:
                        if not has_tp_rows:
                            tp_payload["ghi_chu"] = f"Chưa có dữ liệu xuất hàng thành phẩm cho dự án '{cand_tp_pj}' trong `v_xuat_hang_tp`."
                        tr_tx_tp = {
                            "tool": "execute_readonly_sql",
                            "label": "🏭 Tổng hợp Xuất vật tư đa kho (Kho Thép, Sơn/VLH, VTP — v_giao_dich)",
                            "arguments": {"view": "v_giao_dich", "filter": f"dự án '{cand_tp_pj}' ({len(matched_tx_projs)} tên khớp)"},
                            "summary": f"⚡ Đa kho (Thép + Sơn/VLH + VTP): khớp {len(matched_tx_projs)} tên dự án",
                        }
                        traces_m = ([tr_tp] if tr_tp else []) + [tr_tx_tp]
                        return (
                            f"[DỮ LIỆU ĐÃ TRÍCH XUẤT TỨC THÌ TỪ HỆ THỐNG — TỔNG HỢP ĐA MIỀN THEO DỰ ÁN]\n"
                            f"QUY TẮC TRÌNH BÀY BẮT BUỘC: Người dùng hỏi tổng thể tình hình xuất của dự án (không giới hạn riêng 1 loại). "
                            f"TUYỆT ĐỐI KHÔNG lấy dữ liệu tồn kho SAP ZMM07 (`v_ton_kho`) hay phiếu tăng ca (`v_tang_ca`). "
                            f"Hãy trình bày **TÁCH RIÊNG MỖI LOẠI 1 BẢNG MARKDOWN ĐỘC LẬP** theo đúng 4 mục:\n"
                            f"1. **Bảng 1 — 🚢 Xuất hàng thành phẩm / Cấu kiện (`v_xuat_hang_tp` — Báo cáo Xuất Hàng Thành Phẩm NMVT)**: nêu rõ tổng số phiếu, tổng chuyến/xe, tổng SL (PCS), tổng KL (kg & quy đổi **tấn**), bảng theo hạng mục / tháng gần nhất kèm link ảnh phiếu mẫu bấm được `[Xem ảnh](url)` (nếu dự án chưa có dòng thành phẩm thì ghi rõ 1 dòng).\n"
                            f"2. **Bảng 2 — 🔩 Xuất Kho Thép nguyên liệu (`Kho Thép`)**: tổng khối lượng xuất (Kg & Tấn), số lượt xuất, top mã thép xuất nhiều nhất.\n"
                            f"3. **Bảng 3 — 🎨 Xuất Kho Sơn / Dung môi / Khí / Vật liệu hàn (`Kho Khí Dầu VLH`)**: tách theo ĐVT (L, Kg, Bình...), top mã sơn/dung môi/VLH.\n"
                            f"4. **Bảng 4 — 🧰 Xuất Kho Vật tư phụ (`Kho VTP`)**: hiển thị bảng nếu có phát sinh; loại nào bằng 0 thì ghi rõ 1 dòng là chưa phát sinh xuất.\n\n"
                            f"[KHỐI 1 — XUẤT HÀNG THÀNH PHẨM (`v_xuat_hang_tp`)]:\n{self._dump_compact(tp_payload, max_list=30)}\n\n"
                            f"[KHỐI 2, 3, 4 — XUẤT KHO THÉP, KHO SƠN/KHÍ/VLH, KHO VTP (`v_giao_dich`)]:\n{self._dump_compact(multi_tx_tp, max_list=20)}\n\n"
                            f"[CÂU HỎI CỦA NGƯỜI DÙNG]\n{message}",
                            traces_m,
                        )
                # Kiểu 2: Tra cứu chuyên sâu v_xuat_hang_tp (KHÔNG trộn kho vật tư!)
                if has_tp_rows and tr_tp:
                    return (
                        f"[DỮ LIỆU ĐÃ TRÍCH XUẤT TỨC THÌ TỪ HỆ THỐNG]\n"
                        f"[Dữ liệu Báo cáo Xuất Hàng Thành Phẩm NMVT (`v_xuat_hang_tp` — Google Sheet `Báo cáo Xuất Hàng Thành Phẩm`, tab `Trang tính1`) — nêu rõ tổng số phiếu, số chuyến/xe, tổng SL, tổng KL (kg kèm quy đổi **tấn**), bảng chi tiết đầy đủ và BẮT BUỘC chèn link ảnh Drive bấm được dạng `[Xem ảnh](url)` cho các phiếu/dòng có `link_anh_drive`]:\n"
                        f"{self._dump_compact(tp_payload, max_list=50)}\n\n"
                        f"[CÂU HỎI CỦA NGƯỜI DÙNG]\n{message}",
                        [tr_tp],
                    )
                if not has_tp_rows and tp_is_specific and (matched_driver or xhtp_plate_m or xhtp_slip_m or tp_ck_code) and tp_date_clause:
                    # Trường hợp tài xế / biển số xe không có chuyến vào đúng ngày hỏi -> trả rõ 0 chuyến ngày đó + 10 chuyến gần nhất của tài xế/xe đó!
                    w_nodate = " AND ".join(where_tp)
                    rec_res = self.data_engine.execute_readonly_sql(
                        f"SELECT ngay_xuat, so_phieu, du_an, noi_nhan, tai_xe, so_xe, COUNT(*) AS so_dong, "
                        f"ROUND(SUM(so_luong), 2) AS tong_sl, ROUND(SUM(tong_kl_kg)/1000.0, 3) AS tong_kl_tan, "
                        f"MAX(link_anh_drive) AS link_anh_drive "
                        f"FROM v_xuat_hang_tp WHERE {w_nodate} "
                        f"GROUP BY ngay_xuat, so_phieu, du_an, noi_nhan, tai_xe, so_xe "
                        f"ORDER BY ngay_xuat DESC LIMIT 10"
                    )
                    zero_tp_payload = {
                        "bo_loc": tp_payload["bo_loc"],
                        "ket_luan": f"Không phát sinh chuyến xuất hàng thành phẩm nào khớp chính xác bộ lọc ({tp_payload['bo_loc']}).",
                        "so_chuyen_ngay_hoi": 0,
                        "cac_chuyen_gan_nhat_cua_doi_tuong": rec_res.get("rows", []),
                    }
                    tr_tp_zero = {
                        "tool": "execute_readonly_sql",
                        "label": "🚢 Tra cứu Báo cáo Xuất Hàng Thành Phẩm (v_xuat_hang_tp)",
                        "arguments": {"view": "v_xuat_hang_tp", "filter": tp_payload["bo_loc"]},
                        "summary": f"⚡ Xuất hàng TP ({tp_payload['bo_loc']}): 0 chuyến đúng ngày (kèm {len(rec_res.get('rows', []))} chuyến gần nhất)",
                    }
                    return (
                        f"[DỮ LIỆU ĐÃ TRÍCH XUẤT TỨC THÌ TỪ HỆ THỐNG]\n"
                        f"[Kết quả tra cứu Báo cáo Xuất Hàng Thành Phẩm (`v_xuat_hang_tp`) — không phát sinh chuyến vào đúng ngày hỏi, kèm danh sách các chuyến gần nhất và link ảnh Drive]:\n"
                        f"{self._dump_compact(zero_tp_payload, max_list=15)}\n\n"
                        f"[CÂU HỎI CỦA NGƯỜI DÙNG]\n{message}",
                        [tr_tp_zero],
                    )
            except Exception:
                pass

        # 0a. Danh mục PKL Xuất hàng NMVT (fallback nếu v_danh_muc_pkl còn tồn tại) + Tổng hợp xuất đa kho (v_giao_dich)
        has_pkl_view = self._has_sqlite_object("v_danh_muc_pkl")
        if is_pkl_early and (has_pkl_view or _is_multi_domain_proj_export):
            try:
                lxk_m = re.search(r"\b(lxk[-_ ]?vt\d{2}/\d{2}-\d{3})\b", norm)
                mct_m = re.search(r"\b(10[567]\d{2}-\d{3}|tctn\.[a-z0-9.]+)\b", norm)
                where_pkl: list[str] = ["1=1"]
                pkl_filter_desc: list[str] = []

                if lxk_m:
                    lxk_val = lxk_m.group(1).upper().replace(" ", "-").replace("_", "-")
                    where_pkl.append(f"UPPER(REPLACE(lenh_xuat, ' ', '')) = '{lxk_val.replace(' ', '')}'")
                    pkl_filter_desc.append(f"lệnh {lxk_val}")
                if mct_m:
                    mct_val = mct_m.group(1).upper()
                    where_pkl.append(f"UPPER(ma_cong_trinh) LIKE '%{mct_val}%'")
                    pkl_filter_desc.append(f"mã CT {mct_val}")

                # Lọc trạng thái xuất cụ thể nếu hỏi
                pkl_status_filter = ""
                if "xuat vuot" in norm:
                    pkl_status_filter = "trang_thai_xuat = 'Xuất vượt'"
                elif "dang xuat do" in norm:
                    pkl_status_filter = "trang_thai_xuat = 'Đang xuất dở'"
                elif any(k in norm for k in ("chua xuat du", "chua xuat xong", "con thieu", "chua hoan thanh")):
                    pkl_status_filter = "sl_con_lai > 0"
                elif "chua xuat" in norm:
                    pkl_status_filter = "trang_thai_xuat = 'Chưa xuất'"
                elif "da xuat du" in norm:
                    pkl_status_filter = "trang_thai_xuat = 'Đã xuất đủ'"

                # Lọc nơi đến đặc trưng
                pkl_dest = ""
                for dest_k in ("an ha", "long an", "kings grating", "megal"):
                    if dest_k in norm:
                        pkl_dest = dest_k
                        where_pkl.append(f"vn_norm(noi_den) LIKE '%{dest_k}%'")
                        pkl_filter_desc.append(f"nơi đến {dest_k}")
                        break

                # Khớp dự án linh hoạt (cả có dấu cách, viết liền & mờ lỗi gõ như "mobasa" -> "mombasa")
                def _match_proj_list(cand: str, pool: list[str]) -> list[str]:
                    c_clean = re.sub(r"\s+", " ", cand).strip()
                    if not c_clean:
                        return []
                    c_ns = re.sub(r"\s+", "", c_clean)
                    c_words = [w for w in re.split(r"[\s/\-_()]+", c_clean) if len(w) >= 2]
                    hits: list[str] = []
                    for pj in pool:
                        pj_n = strip_accents(pj)
                        pj_ns = re.sub(r"\s+", "", pj_n)
                        if len(c_clean) <= 3:
                            if re.search(rf"\b{re.escape(c_clean)}\b", pj_n) or (c_clean == "s3" and "apecs3" in pj_ns):
                                hits.append(pj)
                        elif (
                            (c_clean in pj_n)
                            or (len(c_ns) >= 4 and c_ns in pj_ns)
                            or (len(c_words) >= 3 and all(w in pj_n for w in c_words))
                        ):
                            hits.append(pj)
                    if not hits and c_words:
                        # Fallback khớp mờ lỗi chính tả (VD: "mobasa" -> "mombasa", "hung vuon" -> "hung vuong")
                        # Bỏ qua token thuần số để tránh mã công trình "10626" khớp mờ nhầm với năm "2026"!
                        long_cw = [w for w in c_words if len(w) >= 4 and not w.isdigit()]
                        if long_cw:
                            for pj in pool:
                                pj_tokens = [t for t in re.split(r"[\s/\-_()]+", strip_accents(pj)) if len(t) >= 4 and not t.isdigit()]
                                if pj_tokens and all(
                                    any(difflib.SequenceMatcher(None, cw, pt).ratio() >= 0.78 for pt in pj_tokens)
                                    for cw in long_cw
                                ):
                                    hits.append(pj)
                    return hits

                matched_pkl_projects: list[str] = []
                cand_pj = ""
                _pkl_generic_cands = {
                    "cac du an", "tat ca du an", "toan bo du an", "cac cong trinh",
                    "du an", "cong trinh", "tat ca", "toan bo", "cac", "nhung",
                }
                if not lxk_m and not pkl_dest and not mct_m:
                    norm_nospace = re.sub(r"\s+", "", norm)
                    all_pkl_projs: list[str] = []
                    if has_pkl_view:
                        proj_res = self.data_engine.execute_readonly_sql(
                            "SELECT DISTINCT du_an FROM v_danh_muc_pkl WHERE TRIM(COALESCE(du_an,'')) != ''"
                        )
                        all_pkl_projs = [str(r.get("du_an") or "").strip() for r in proj_res.get("rows", [])]
                    # 1) Thử tách cụm sau "hang xuat cua" / "du an" / "cong trinh" / "hang"
                    m_pj_pkl = re.search(
                        r"\b(?:hang xuat cua|hang da xuat cua|xuat hang cua|tinh hinh xuat cua|hang xuat|du an|cong trinh|hang)\s+([a-z0-9\s\-_()/]{2,45}?)(?:\s+(?:trong|tai|o|cua|pkl|can xuat|xuat|con|tien do|bao nhieu|la|co|trang thai|chua|dang|nhung|gom|chi tiet|di)\b|$)",
                        norm,
                    )
                    cand_pj = re.sub(r"\b(?:trong|pkl|packing list|danh muc)\b", " ", m_pj_pkl.group(1)).strip() if m_pj_pkl else ""
                    cand_pj = re.sub(r"\s+", " ", cand_pj).strip()
                    if cand_pj in _pkl_generic_cands or cand_pj.startswith("di "):
                        cand_pj = ""
                    if cand_pj and all_pkl_projs:
                        matched_pkl_projects = _match_proj_list(cand_pj, all_pkl_projs)
                    if not matched_pkl_projects:
                        first_alias_hit = ""
                        for alias in (
                            "apec s2", "apec s3", "apecs3", "khu s3", "hung vuong", "phu quoc",
                            "nui chua chan", "cau di bo", "song sai gon", "nui tuyet", "cau co may",
                            "bison", "rmg", "shiplift", "facade", "mombasa", "pomina", "can gio", "truong sa",
                            "s2", "s3",
                        ):
                            alias_hit = (
                                bool(re.search(rf"\b{re.escape(alias)}\b", norm))
                                if len(alias) <= 3
                                else (alias in norm or alias.replace(" ", "") in norm_nospace)
                            )
                            if alias_hit:
                                if not first_alias_hit:
                                    first_alias_hit = alias
                                if all_pkl_projs:
                                    matched_pkl_projects = _match_proj_list(alias, all_pkl_projs)
                                    if matched_pkl_projects:
                                        cand_pj = alias
                                        break
                                else:
                                    cand_pj = alias
                                    break
                        if not cand_pj and first_alias_hit:
                            cand_pj = first_alias_hit
                    if matched_pkl_projects:
                        or_pj = " OR ".join(f"du_an = '{p.replace(chr(39), chr(39)*2)}'" for p in matched_pkl_projects[:12])
                        where_pkl.append(f"({or_pj})")
                        pkl_filter_desc.append(f"dự án '{cand_pj}' ({len(matched_pkl_projects)} tên khớp)")

                # Lọc mã cấu kiện cụ thể (VD: TC049, TS1714-A, VB073) nếu chưa khớp lệnh/dự án
                pkl_ck_code = ""
                if not lxk_m and not matched_pkl_projects and not mct_m:
                    m_ck = re.search(r"\b(?:ma cau kien|cau kien)\s+([a-z0-9][a-z0-9\-./]{2,24})\b", norm)
                    if m_ck and m_ck.group(1) not in ("nao", "nay", "can", "xuat", "cua", "trong", "du", "an"):
                        pkl_ck_code = m_ck.group(1).upper()
                        where_pkl.append(f"UPPER(ma_cau_kien) LIKE '%{pkl_ck_code}%'")
                        pkl_filter_desc.append(f"cấu kiện {pkl_ck_code}")

                if pkl_status_filter:
                    where_pkl.append(pkl_status_filter)
                    pkl_filter_desc.append(pkl_status_filter)

                w_pkl_sql = " AND ".join(where_pkl)
                kpi_row: dict[str, Any] = {"tong_dong": 0}
                # Nếu người dùng hỏi xuất đa miền cho 1 dự án cụ thể (cand_pj) mà không khớp dự án nào trong PKL -> không lấy toàn bộ 11k dòng PKL!
                should_query_pkl = has_pkl_view and not (
                    _is_multi_domain_proj_export and cand_pj and not matched_pkl_projects and not lxk_m and not mct_m and not pkl_dest
                )
                if should_query_pkl:
                    kpi_res = self.data_engine.execute_readonly_sql(
                        f"SELECT COUNT(*) AS tong_dong, COUNT(DISTINCT du_an) AS so_du_an, COUNT(DISTINCT lenh_xuat) AS so_lenh, "
                        f"ROUND(SUM(sl_can_xuat), 2) AS tong_sl_can_xuat, ROUND(SUM(sl_xuat_thuc_te), 2) AS tong_sl_xuat_thuc_te, "
                        f"ROUND(SUM(sl_con_lai), 2) AS tong_sl_con_lai, ROUND(SUM(sl_xuat_vuot), 2) AS tong_sl_xuat_vuot, "
                        f"ROUND(SUM(kl_can_xuat), 2) AS tong_kl_can_xuat_kg, ROUND(SUM(kl_xuat_thuc_te), 2) AS tong_kl_xuat_thuc_te_kg, "
                        f"ROUND(SUM(kl_con_lai), 2) AS tong_kl_con_lai_kg, "
                        f"ROUND(SUM(kl_can_xuat) / 1000.0, 3) AS tong_kl_can_xuat_tan, "
                        f"ROUND(SUM(kl_xuat_thuc_te) / 1000.0, 3) AS tong_kl_xuat_thuc_te_tan, "
                        f"ROUND(SUM(kl_con_lai) / 1000.0, 3) AS tong_kl_con_lai_tan "
                        f"FROM v_danh_muc_pkl WHERE {w_pkl_sql}"
                    )
                    kpi_row = (kpi_res.get("rows") or [{}])[0]

                has_pkl_rows = int(kpi_row.get("tong_dong") or 0) > 0
                pkl_payload: dict[str, Any] = {
                    "bo_loc": ", ".join(pkl_filter_desc) or (f"dự án '{cand_pj}'" if cand_pj else "Toàn bộ danh mục PKL"),
                    "tong_kpi": kpi_row,
                    "ghi_chu": (
                        ""
                        if has_pkl_rows
                        else (
                            f"Chưa có dòng PKL nào khớp dự án '{cand_pj}' trong `v_danh_muc_pkl` (PKL = 0)."
                            if has_pkl_view
                            else "Bảng `v_danh_muc_pkl` đang đồng bộ dữ liệu, tạm chưa có dòng PKL (PKL = 0)."
                        )
                    ),
                }
                tr_pkl: dict[str, Any] | None = None
                if has_pkl_rows:
                    st_res = self.data_engine.execute_readonly_sql(
                        f"SELECT trang_thai_xuat, COUNT(*) AS so_dong, ROUND(SUM(sl_can_xuat), 2) AS sl_can_xuat, "
                        f"ROUND(SUM(sl_xuat_thuc_te), 2) AS sl_thuc_te, ROUND(SUM(sl_con_lai), 2) AS sl_con_lai, "
                        f"ROUND(SUM(kl_can_xuat)/1000.0, 3) AS kl_can_tan, ROUND(SUM(kl_con_lai)/1000.0, 3) AS kl_con_lai_tan "
                        f"FROM v_danh_muc_pkl WHERE {w_pkl_sql} GROUP BY trang_thai_xuat ORDER BY so_dong DESC"
                    )
                    pkl_payload["thong_ke_trang_thai"] = st_res.get("rows", [])

                    if lxk_m or pkl_ck_code or pkl_dest or (pkl_status_filter and not matched_pkl_projects):
                        # Trường hợp 3: Lệnh xuất / Cấu kiện / Nơi đến / Trạng thái cụ thể
                        det_res = self.data_engine.execute_readonly_sql(
                            f"SELECT du_an, hang_muc, lenh_xuat, ma_cau_kien, quy_cach, sl_can_xuat, kl_rieng, "
                            f"kl_can_xuat, sl_xuat_thuc_te, kl_xuat_thuc_te, sl_con_lai, kl_con_lai, sl_xuat_vuot, "
                            f"tien_do_pct, trang_thai_xuat, noi_den, so_xe "
                            f"FROM v_danh_muc_pkl WHERE {w_pkl_sql} ORDER BY kl_con_lai DESC, kl_can_xuat DESC LIMIT 50"
                        )
                        pkl_payload["chi_tiet_cau_kien"] = det_res.get("rows", [])
                    elif matched_pkl_projects or mct_m:
                        # Trường hợp 2: Theo Dự án cụ thể -> KPI từng dự án + Hạng mục + Top 40 Lệnh + Cấu kiện xuất dở/vượt/chưa xuất
                        pj_kpi = self.data_engine.execute_readonly_sql(
                            f"SELECT du_an, ma_cong_trinh, COUNT(*) AS so_dong, COUNT(DISTINCT lenh_xuat) AS so_lenh, "
                            f"ROUND(SUM(sl_can_xuat), 2) AS sl_can_xuat, ROUND(SUM(sl_xuat_thuc_te), 2) AS sl_thuc_te, "
                            f"ROUND(SUM(sl_con_lai), 2) AS sl_con_lai, ROUND(SUM(kl_can_xuat), 2) AS kl_can_kg, "
                            f"ROUND(SUM(kl_xuat_thuc_te), 2) AS kl_thuc_te_kg, ROUND(SUM(kl_con_lai), 2) AS kl_con_lai_kg, "
                            f"ROUND(SUM(kl_can_xuat)/1000.0, 3) AS kl_can_tan, ROUND(SUM(kl_xuat_thuc_te)/1000.0, 3) AS kl_thuc_te_tan, "
                            f"ROUND(SUM(kl_con_lai)/1000.0, 3) AS kl_con_lai_tan "
                            f"FROM v_danh_muc_pkl WHERE {w_pkl_sql} GROUP BY du_an, ma_cong_trinh ORDER BY kl_can_kg DESC"
                        )
                        hm_res = self.data_engine.execute_readonly_sql(
                            f"SELECT du_an, hang_muc, COUNT(*) AS so_dong, ROUND(SUM(sl_can_xuat), 2) AS sl_can, "
                            f"ROUND(SUM(sl_xuat_thuc_te), 2) AS sl_thuc_te, ROUND(SUM(sl_con_lai), 2) AS sl_con_lai, "
                            f"ROUND(SUM(kl_can_xuat)/1000.0, 3) AS kl_can_tan, ROUND(SUM(kl_con_lai)/1000.0, 3) AS kl_con_lai_tan "
                            f"FROM v_danh_muc_pkl WHERE {w_pkl_sql} GROUP BY du_an, hang_muc ORDER BY kl_con_lai_tan DESC, kl_can_tan DESC LIMIT 40"
                        )
                        lx_res = self.data_engine.execute_readonly_sql(
                            f"SELECT lenh_xuat, noi_den, trang_thai_xuat, COUNT(*) AS so_ck, "
                            f"ROUND(SUM(sl_can_xuat), 2) AS sl_can, ROUND(SUM(sl_xuat_thuc_te), 2) AS sl_thuc_te, "
                            f"ROUND(SUM(sl_con_lai), 2) AS sl_con_lai, ROUND(SUM(kl_can_xuat), 2) AS kl_can_kg "
                            f"FROM v_danh_muc_pkl WHERE {w_pkl_sql} GROUP BY lenh_xuat, noi_den, trang_thai_xuat ORDER BY sl_con_lai DESC, kl_can_kg DESC LIMIT 30"
                        )
                        issue_res = self.data_engine.execute_readonly_sql(
                            f"SELECT du_an, hang_muc, lenh_xuat, ma_cau_kien, quy_cach, sl_can_xuat, kl_rieng, "
                            f"sl_xuat_thuc_te, sl_con_lai, kl_con_lai, sl_xuat_vuot, trang_thai_xuat "
                            f"FROM v_danh_muc_pkl WHERE {w_pkl_sql} AND trang_thai_xuat IN ('Đang xuất dở', 'Xuất vượt', 'Chưa xuất') "
                            f"ORDER BY kl_con_lai DESC, sl_xuat_vuot DESC LIMIT 25"
                        )
                        pkl_payload["tong_hop_theo_du_an"] = pj_kpi.get("rows", [])
                        pkl_payload["tong_hop_theo_hang_muc"] = hm_res.get("rows", [])
                        pkl_payload["tong_hop_theo_lenh_xuat"] = lx_res.get("rows", [])
                        if issue_res.get("rows"):
                            pkl_payload["cau_kien_can_luu_y"] = issue_res.get("rows", [])
                    else:
                        # Trường hợp 1: Tổng quan toàn bộ 65 dự án trong PKL (KHÔNG cắt cụt!)
                        all_pj_res = self.data_engine.execute_readonly_sql(
                            f"SELECT du_an, ma_cong_trinh, COUNT(*) AS so_dong, COUNT(DISTINCT lenh_xuat) AS so_lenh, "
                            f"ROUND(SUM(sl_can_xuat), 2) AS sl_can, ROUND(SUM(sl_xuat_thuc_te), 2) AS sl_thuc_te, "
                            f"ROUND(SUM(sl_con_lai), 2) AS sl_con_lai, ROUND(SUM(kl_can_xuat)/1000.0, 3) AS kl_can_tan, "
                            f"ROUND(SUM(kl_xuat_thuc_te)/1000.0, 3) AS kl_thuc_te_tan, ROUND(SUM(kl_con_lai)/1000.0, 3) AS kl_con_lai_tan "
                            f"FROM v_danh_muc_pkl WHERE {w_pkl_sql} GROUP BY du_an, ma_cong_trinh "
                            f"ORDER BY kl_con_lai_tan DESC, kl_can_tan DESC LIMIT 75"
                        )
                        alert_res = self.data_engine.execute_readonly_sql(
                            f"SELECT du_an, lenh_xuat, ma_cau_kien, sl_can_xuat, sl_xuat_thuc_te, sl_con_lai, sl_xuat_vuot, kl_con_lai, trang_thai_xuat "
                            f"FROM v_danh_muc_pkl WHERE {w_pkl_sql} AND trang_thai_xuat IN ('Đang xuất dở', 'Xuất vượt') "
                            f"ORDER BY kl_con_lai DESC, sl_xuat_vuot DESC LIMIT 20"
                        )
                        pkl_payload["tong_hop_toan_bo_du_an"] = all_pj_res.get("rows", [])
                        if alert_res.get("rows"):
                            pkl_payload["cac_dong_xuat_do_hoac_vuot_noi_bat"] = alert_res.get("rows", [])

                    tr_pkl = {
                        "tool": "execute_readonly_sql",
                        "label": "📦 Tra cứu Danh mục PKL Xuất hàng (v_danh_muc_pkl)",
                        "arguments": {"view": "v_danh_muc_pkl", "filter": pkl_payload["bo_loc"]},
                        "summary": f"⚡ PKL NMVT ({pkl_payload['bo_loc']}): {kpi_row.get('tong_dong', 0):,} dòng / {kpi_row.get('so_du_an', 0)} dự án / {kpi_row.get('tong_kl_can_xuat_tan', 0):,.2f} tấn",
                    }

                # Nếu người dùng hỏi tổng thể xuất hàng của 1 dự án (VD: "hàng mobasa xuất được bao nhiêu", "hàng S2 xuất được bao nhiêu")
                # LUÔN truy vấn thêm Kho Thép + Kho Sơn/VLH + Kho VTP từ v_giao_dich, KỂ CẢ KHI v_danh_muc_pkl chưa có dòng / đang đồng bộ!
                if _is_multi_domain_proj_export and cand_pj and self._has_sqlite_object("v_giao_dich"):
                    tx_projs_res = self.data_engine.execute_readonly_sql(
                        "SELECT DISTINCT du_an FROM v_giao_dich WHERE is_main = 1 AND loai_gd = 'XUAT' AND TRIM(COALESCE(du_an,'')) != ''"
                    )
                    all_tx_projs = [str(r.get("du_an") or "").strip() for r in tx_projs_res.get("rows", [])]
                    matched_tx_projs = _match_proj_list(cand_pj, all_tx_projs)
                    multi_tx: dict[str, Any] = {
                        "du_an_khop_kho_vat_tu": matched_tx_projs[:15],
                        "kho_thep": {"tong_hop": [], "chi_tiet_top": []},
                        "kho_son_khi_dau_vlh": {"tong_hop": [], "chi_tiet_top": []},
                        "kho_vtp": {"tong_hop": [], "chi_tiet_top": []},
                    }
                    if matched_tx_projs:
                        or_tx = " OR ".join(f"du_an = '{p.replace(chr(39), chr(39)*2)}'" for p in matched_tx_projs[:20])
                        for kho_name, key_out, lim_top in (
                            ("Kho Thép", "kho_thep", 15),
                            ("Kho Khí Dầu VLH", "kho_son_khi_dau_vlh", 15),
                            ("Kho VTP", "kho_vtp", 10),
                        ):
                            s_res = self.data_engine.execute_readonly_sql(
                                f"SELECT dvt, COUNT(*) AS so_luot, ROUND(SUM(ABS(so_luong)), 2) AS tong_xuat "
                                f"FROM v_giao_dich WHERE is_main = 1 AND loai_gd = 'XUAT' AND kho = '{kho_name}' AND ({or_tx}) "
                                f"GROUP BY dvt ORDER BY tong_xuat DESC"
                            )
                            d_res = self.data_engine.execute_readonly_sql(
                                f"SELECT ma_vt, ten_vt, dvt, COUNT(*) AS so_luot, ROUND(SUM(ABS(so_luong)), 2) AS tong_xuat "
                                f"FROM v_giao_dich WHERE is_main = 1 AND loai_gd = 'XUAT' AND kho = '{kho_name}' AND ({or_tx}) "
                                f"GROUP BY ma_vt, ten_vt, dvt ORDER BY tong_xuat DESC LIMIT {lim_top}"
                            )
                            multi_tx[key_out] = {
                                "tong_hop": s_res.get("rows", []),
                                "chi_tiet_top": d_res.get("rows", []),
                            }
                    if matched_tx_projs:
                        tr_tx = {
                            "tool": "execute_readonly_sql",
                            "label": "🏭 Tổng hợp Xuất vật tư đa kho (Kho Thép, Sơn/VLH, VTP — v_giao_dich)",
                            "arguments": {"view": "v_giao_dich", "filter": f"dự án '{cand_pj}' ({len(matched_tx_projs)} tên khớp)"},
                            "summary": f"⚡ Đa kho (Thép + Sơn/VLH + VTP): khớp {len(matched_tx_projs)} tên dự án",
                        }
                        return (
                            f"[DỮ LIỆU ĐÃ TRÍCH XUẤT TỨC THÌ TỪ HỆ THỐNG — TỔNG HỢP XUẤT ĐA KHO THEO DỰ ÁN]\n"
                            f"QUY TẮC TRÌNH BÀY BẮT BUỘC: Người dùng hỏi tổng thể tình hình xuất của dự án (không giới hạn riêng 1 kho). "
                            f"TUYỆT ĐỐI KHÔNG lấy dữ liệu tồn kho SAP ZMM07 (`v_ton_kho`) hay phiếu tăng ca (`v_tang_ca`). "
                            f"Hãy trình bày **TÁCH RIÊNG MỖI KHO 1 BẢNG MARKDOWN ĐỘC LẬP** (không gộp chung các kho vào 1 bảng) theo 3 mục:\n"
                            f"1. **Bảng 1 — 🔩 Xuất Kho Thép nguyên liệu (`Kho Thép`)**: tổng khối lượng xuất (Kg & Tấn), số lượt xuất, top mã thép xuất nhiều nhất.\n"
                            f"2. **Bảng 2 — 🎨 Xuất Kho Sơn / Dung môi / Khí / Vật liệu hàn (`Kho Khí Dầu VLH`)**: tách theo ĐVT (L, Kg, Bình...), top mã sơn/dung môi/VLH.\n"
                            f"3. **Bảng 3 — 🧰 Xuất Kho Vật tư phụ (`Kho VTP`)**: hiển thị bảng nếu có phát sinh; loại nào bằng 0 thì ghi rõ 1 dòng là chưa phát sinh xuất.\n\n"
                            f"[XUẤT KHO THÉP, KHO SƠN/KHÍ/VLH, KHO VTP (`v_giao_dich`)]:\n{self._dump_compact(multi_tx, max_list=20)}\n\n"
                            f"[CÂU HỎI CỦA NGƯỜI DÙNG]\n{message}",
                            [tr_tx],
                        )
                if has_pkl_rows and tr_pkl:
                    return (
                        f"[DỮ LIỆU ĐÃ TRÍCH XUẤT TỨC THÌ TỪ HỆ THỐNG]\n"
                        f"[Dữ liệu Danh mục PKL Xuất hàng NMVT (`v_danh_muc_pkl` — Google Sheet `PKL XUẤT HÀNG NMVT`, tab `DANH MỤC PKL`) — nêu rõ SL cần xuất (Cột J), KL riêng (Cột K), SL xuất thực tế (Cột Q), SL & KL còn lại (ghi rõ kg kèm quy đổi **tấn** cho dự án lớn), và cảnh báo các dòng `Đang xuất dở` / `Xuất vượt` nếu có]:\n"
                        f"{self._dump_compact(pkl_payload, max_list=75)}\n\n"
                        f"[CÂU HỎI CỦA NGƯỜI DÙNG]\n{message}",
                        [tr_pkl],
                    )
            except Exception:
                pass

        # 0b. Nợ Phiếu Xuất Thép theo tấm/cây (View #10 v_no_phieu_thep — Kho Thép: tab Thép + TienDo_DB)
        # Đặt TRƯỚC Section 1 (get_slip_details) để câu hỏi nợ phiếu 49xxxxxxxx trả chuẩn số tấm/cây còn nợ!
        steel_slip_m = re.search(r"\b(49\d{8})\b", norm)
        steel_lenh_m = re.search(r"\b(?:so\s+lenh|lenh|reservation)\s*[:#]?\s*(\d{4,10})\b", norm)
        is_steel_debt_q = (
            not is_doc_intent
            and not is_gas_debt_intent
            and not is_pkl_early
            and (
                any(k in norm for k in ("no phieu", "con no", "phieu thep", "chua cap", "tien do cap", "cap du chua", "da cap bao nhieu", "tiendo_db", "cap thieu", "thieu thep", "thieu may tam", "thieu may cay"))
                or ("con thieu" in norm and any(k in norm for k in ("phieu", "thep", "tam", "cay", "lenh")))
                or (bool(steel_slip_m) and any(k in norm for k in ("no", "thieu", "chua cap", "da cap", "tien do", "tam", "cay", "thep")))
                or bool(steel_lenh_m)
            )
        )
        if is_steel_debt_q and self._has_sqlite_object("v_no_phieu_thep"):
            try:
                sd_cols = (
                    "ngay_phieu, so_phieu, so_lenh, du_an, ma_vt, ten_vt, batch, kl_kg, "
                    "sl_phieu, sl_da_cap, sl_con_no, dvt, trang_thai_cap, vi_tri_xuong, vi_tri_xuat, lan_cap_gan_nhat, lich_su_cap"
                )
                where_sd = ["1=1"]
                has_specific_slip_or_lenh = False
                if steel_slip_m:
                    where_sd.append(f"so_phieu = '{steel_slip_m.group(1)}'")
                    has_specific_slip_or_lenh = True
                if steel_lenh_m:
                    where_sd.append(f"so_lenh = '{steel_lenh_m.group(1)}'")
                    has_specific_slip_or_lenh = True
                ma_vt_sd_m = re.search(r"\b((?!20[12]\d[01]\d[0-3]\d)(?!17\d{8})[1-9]\d{7})\b", norm)
                if ma_vt_sd_m:
                    where_sd.append(f"ma_vt = '{ma_vt_sd_m.group(1)}'")

                # Lọc theo tháng / ngày nếu hỏi tổng hợp theo kỳ (VD: "trong tháng 12")
                if not has_specific_slip_or_lenh:
                    vn_td_sd = dt.datetime.now(dt.timezone(dt.timedelta(hours=7))).date()
                    m_dmy_sd = re.search(r"\b(\d{1,2})[./-](\d{1,2})(?:[./-](20\d{2}|\d{2}))?\b", norm)
                    if m_dmy_sd:
                        dd_s, mm_s = int(m_dmy_sd.group(1)), int(m_dmy_sd.group(2))
                        yy_s = (2000 + int(m_dmy_sd.group(3)) if int(m_dmy_sd.group(3)) < 100 else int(m_dmy_sd.group(3))) if m_dmy_sd.group(3) else vn_td_sd.year
                        if 1 <= mm_s <= 12 and 1 <= dd_s <= 31:
                            where_sd.append(f"ngay_phieu = '{yy_s:04d}-{mm_s:02d}-{dd_s:02d}'")
                    elif "thang nay" in norm:
                        where_sd.append(f"ngay_phieu LIKE '{vn_td_sd.year:04d}-{vn_td_sd.month:02d}%'")
                    elif "thang truoc" in norm:
                        pm_s = vn_td_sd.replace(day=1) - dt.timedelta(days=1)
                        where_sd.append(f"ngay_phieu LIKE '{pm_s.year:04d}-{pm_s.month:02d}%'")
                    else:
                        m_mo_sd = re.search(r"(?:thang\s*|(?<![a-z0-9])t)(\d{1,2})(?:\s*(?:[/-]|nam\s*)(20\d{2}|\d{2}))?\b", norm)
                        if m_mo_sd and 1 <= int(m_mo_sd.group(1)) <= 12:
                            mm_s = int(m_mo_sd.group(1))
                            yy_s = (2000 + int(m_mo_sd.group(2)) if int(m_mo_sd.group(2)) < 100 else int(m_mo_sd.group(2))) if m_mo_sd.group(2) else vn_td_sd.year
                            where_sd.append(f"ngay_phieu LIKE '{yy_s:04d}-{mm_s:02d}%'")

                    # Lọc theo tên dự án nếu có (khớp trực tiếp với danh sách dự án thật trong v_no_phieu_thep)
                    m_proj_sd = re.search(r"\b(?:du an|cong trinh)\s+([a-z0-9\s\-]{2,35}?)(?:\s+(?:dang|con|no|thieu|co|phieu|bao nhieu|la|trong|thang)\b|$)", norm)
                    if m_proj_sd:
                        proj_kw = m_proj_sd.group(1).strip()
                        if proj_kw and len(proj_kw) >= 2:
                            safe_pk = proj_kw.replace("'", "''")
                            where_sd.append(f"vn_norm(du_an) LIKE '%{safe_pk}%'")

                    # Mặc định chỉ lấy các dòng còn nợ khi hỏi danh sách phiếu đang còn nợ / chưa cấp / còn thiếu
                    if any(k in norm for k in ("con no", "dang no", "no phieu", "chua cap", "phieu thep", "con thieu", "cap thieu", "thieu")):
                        where_sd.append("sl_con_no > 0")

                w_sd_sql = " AND ".join(where_sd)
                sd_sum_res = self.data_engine.execute_readonly_sql(
                    f"SELECT COUNT(*) AS so_dong, COUNT(DISTINCT so_phieu) AS so_phieu, "
                    f"ROUND(SUM(sl_phieu), 3) AS tong_sl_phieu, ROUND(SUM(sl_da_cap), 3) AS tong_sl_da_cap, "
                    f"ROUND(SUM(sl_con_no), 3) AS tong_sl_con_no, "
                    f"SUM(CASE WHEN trang_thai_cap = 'Chưa cấp' THEN 1 ELSE 0 END) AS so_chua_cap, "
                    f"SUM(CASE WHEN trang_thai_cap = 'Còn nợ' THEN 1 ELSE 0 END) AS so_con_no, "
                    f"SUM(CASE WHEN trang_thai_cap = 'Đã cấp đủ' THEN 1 ELSE 0 END) AS so_da_cap_du "
                    f"FROM v_no_phieu_thep WHERE {w_sd_sql}"
                )
                sd_rows_res = self.data_engine.execute_readonly_sql(
                    f"SELECT {sd_cols} FROM v_no_phieu_thep WHERE {w_sd_sql} "
                    f"ORDER BY sl_con_no DESC, ngay_phieu DESC, so_phieu DESC LIMIT 40"
                )
                sd_rows = sd_rows_res.get("rows", [])
                sd_stats = (sd_sum_res.get("rows") or [{}])[0]
                # Nếu hỏi nợ phiếu thép của 1 mã VT / dự án / phiếu cụ thể mà sl_con_no > 0 trả 0 dòng (tức là đã cấp đủ hết) -> trả rõ 0 dòng nợ thay vì rơi sang search_materials (ZMM07)!
                if not sd_rows and "sl_con_no > 0" in where_sd and (ma_vt_sd_m or has_specific_slip_or_lenh or any(w.startswith("vn_norm(du_an)") for w in where_sd)):
                    w_all_sd = " AND ".join(w for w in where_sd if w != "sl_con_no > 0")
                    chk_all_res = self.data_engine.execute_readonly_sql(
                        f"SELECT {sd_cols} FROM v_no_phieu_thep WHERE {w_all_sd} ORDER BY ngay_phieu DESC LIMIT 15"
                    )
                    all_sd_rows = chk_all_res.get("rows", [])
                    tr_sd_zero = {
                        "tool": "execute_readonly_sql",
                        "label": "🔩 Tra cứu Nợ Phiếu Xuất Thép (v_no_phieu_thep)",
                        "arguments": {"view": "v_no_phieu_thep", "ma_vt": ma_vt_sd_m.group(1) if ma_vt_sd_m else "", "so_phieu": steel_slip_m.group(1) if steel_slip_m else ""},
                        "summary": f"⚡ Nợ phiếu thép (v_no_phieu_thep): 0 dòng còn nợ (tổng {len(all_sd_rows)} dòng lịch sử đã cấp đủ)",
                    }
                    zero_payload = {
                        "ket_luan": "KHÔNG còn nợ phiếu xuất thép (tất cả các phiếu khớp điều kiện đã cấp đủ 100%, sl_con_no = 0).",
                        "so_dong_con_no": 0,
                        "tong_sl_con_no": 0.0,
                        "cac_phieu_da_cap_du_gan_nhat": all_sd_rows,
                    }
                    return (
                        f"[DỮ LIỆU ĐÃ TRÍCH XUẤT TỨC THÌ TỪ HỆ THỐNG]\n"
                        f"[Kết quả tra cứu Nợ Phiếu Xuất Thép (`v_no_phieu_thep`) — KHÔNG còn nợ (`sl_con_no = 0`), nêu rõ các phiếu liên quan đã cấp đủ]:\n"
                        f"{self._dump_compact(zero_payload, max_list=20)}\n\n"
                        f"[CÂU HỎI CỦA NGƯỜI DÙNG]\n{message}",
                        [tr_sd_zero],
                    )
                if sd_rows:
                    sd_payload: dict[str, Any] = {
                        "tong_hop": sd_stats,
                        "chi_tiet_dong_vat_tu": sd_rows,
                    }
                    if not has_specific_slip_or_lenh and int(sd_stats.get("so_phieu") or 0) > 1:
                        grp_res = self.data_engine.execute_readonly_sql(
                            f"SELECT ngay_phieu, so_phieu, du_an, COUNT(*) AS so_ma_no, "
                            f"ROUND(SUM(sl_phieu), 2) AS sl_phieu, ROUND(SUM(sl_da_cap), 2) AS sl_da_cap, "
                            f"ROUND(SUM(sl_con_no), 2) AS sl_con_no, MAX(dvt) AS dvt, MAX(trang_thai_cap) AS trang_thai "
                            f"FROM v_no_phieu_thep WHERE {w_sd_sql} "
                            f"GROUP BY ngay_phieu, so_phieu, du_an ORDER BY ngay_phieu DESC, sl_con_no DESC LIMIT 30"
                        )
                        sd_payload["tong_hop_theo_so_phieu"] = grp_res.get("rows", [])
                    tr_sd = {
                        "tool": "execute_readonly_sql",
                        "label": "🔩 Tra cứu Nợ Phiếu Xuất Thép (v_no_phieu_thep)",
                        "arguments": {"view": "v_no_phieu_thep", "so_phieu": steel_slip_m.group(1) if steel_slip_m else "", "so_lenh": steel_lenh_m.group(1) if steel_lenh_m else ""},
                        "summary": f"⚡ Nợ phiếu thép (v_no_phieu_thep): {sd_stats.get('so_phieu', 0)} phiếu / {sd_stats.get('so_dong', len(sd_rows))} dòng (còn nợ {sd_stats.get('tong_sl_con_no', 0)})",
                    }
                    return (
                        f"[DỮ LIỆU ĐÃ TRÍCH XUẤT TỨC THÌ TỪ HỆ THỐNG]\n"
                        f"[Dữ liệu Nợ Phiếu Xuất Thép theo Tấm/Cây (`v_no_phieu_thep` — Google Sheet Kho Thép, tab `Thép` & `TienDo_DB`) — trình bày rõ Số phiếu, Số lệnh, Ngày, Dự án, Mã/Tên VT, Batch, SL Phiếu, SL Đã cấp, **SL Còn nợ (tấm/cây)**, Trạng thái (`Chưa cấp`/`Còn nợ`/`Đã cấp đủ`), Lịch sử cấp]:\n"
                        f"{self._dump_compact(sd_payload, max_list=40)}\n\n"
                        f"[CÂU HỎI CỦA NGƯỜI DÙNG]\n{message}",
                        [tr_sd],
                    )
            except Exception:
                pass

        # 1. Mã phiếu kho / Số chứng từ SAP Material Document / IB / SL-000...
        slip_match = re.search(r"\b(p[nxdk][kc][-_]?\d{4}[-_]?\d+|sl-\d{5,}|49\d{8}|18\d{8}|41\d{8})\b", norm)
        if slip_match:
            code = slip_match.group(1).upper()
            res, brief = self._execute_tool("get_slip_details", {"slip_code_or_material": code})
            traces.append({"tool": "get_slip_details", "label": TOOL_LABELS_VN["get_slip_details"], "arguments": {"slip_code_or_material": code}, "summary": f"⚡ {brief}"})
            blocks.append(f"[Chi tiết chứng từ / phiếu {code}]:\n{self._dump_compact(res)}")

        # 2. Tài liệu Quy trình SOP / Hướng dẫn SAP MM (PDF) / ISO / Mô tả công việc (JD, SOW, OC) / Tài liệu mới tải lên
        if is_doc_intent:
            res, brief = self._execute_tool("search_sop_documents", {"query": message, "top_k": 4})
            traces.append({"tool": "search_sop_documents", "label": TOOL_LABELS_VN["search_sop_documents"], "arguments": {"query": message}, "summary": f"⚡ {brief}"})
            blocks.append(f"[Tài liệu Quy trình / Hướng dẫn PDF & Word khớp nhất]:\n{self._dump_compact(res)}")

        # 2b. Tra cứu Công nợ Vỏ Khí (Argon, CO2, Gas lớn, Oxy lỏng, Nitơ, Ferroline...) -> trích xuất tức thì < 3ms
        if is_gas_debt_intent:
            m_mo_gd = re.search(r"(?:thang\s*|(?<![a-z0-9])t)(\d{1,2})\b", norm)
            m_yr_gd = re.search(r"\b(202[4-9])\b", norm)
            gd_month = int(m_mo_gd.group(1)) if m_mo_gd and 1 <= int(m_mo_gd.group(1)) <= 12 else None
            gd_year = int(m_yr_gd.group(1)) if m_yr_gd else (dt.date.today().year if gd_month else None)
            gd_gas = ""
            for g_cand in ("argon", "ferroline", "co2 pn", "c02 pn", "oxy long 16-40l", "oxy long 16", "oxy chai 50l", "oxy long", "gas lon - dk", "gas lon", "nito", "co2", "c02", "oxy", "gas"):
                if g_cand in norm:
                    gd_gas = g_cand
                    break
            gd_args = {"gas_keyword": gd_gas, "month": gd_month, "year": gd_year}
            res_gd, brief_gd = self._execute_tool("query_gas_debt", gd_args)
            if res_gd.get("matched_count", 0) > 0:
                traces.append({"tool": "query_gas_debt", "label": TOOL_LABELS_VN["query_gas_debt"], "arguments": gd_args, "summary": f"⚡ {brief_gd}"})
                blocks.append(f"[Dữ liệu Công nợ Vỏ Khí Nhà máy Vũng Tàu (số dương = đang nợ vỏ NCC, số âm = đã trả dư vỏ trong tháng; dòng TỔNG = lũy kế hiện tại)]:\n{self._dump_compact(res_gd, max_list=40)}")

        # 2c. Theo dõi Đề nghị mua hàng PR (View v_theo_doi_pr — Google Sheet Kho VTP, tab theo dõi PR)
        pr_num_m = re.search(r"\b(17\d{8})\b", norm)
        is_pr_tracker_q = (
            not is_doc_intent
            and (
                bool(pr_num_m)
                or bool(re.search(r"\bpr\b", norm))
                or any(k in norm for k in ("theo doi pr", "so pr", "de nghi mua", "keo po", "chua po", "nguoi mua hang", "thy linh", "bich tram", "dieu thanh", "huyen vy", "pham thi truyen"))
            )
        )
        if is_pr_tracker_q and self._has_sqlite_object("v_theo_doi_pr"):
            try:
                pr_cols = (
                    "stt, ngay_pr, so_pr, du_an, ma_vt, ten_vt, dvt, batch, so_luong_pr, "
                    "noi_giao_hang, nguoi_de_nghi, nguoi_mua_hang, ghi_chu, "
                    "sl_ve_chua_po, sl_da_nhap_kho, sl_chua_ve, ngay_kiem_tra, trang_thai, chi_tiet_trang_thai"
                )
                where_pr = ["1=1"]
                if pr_num_m:
                    where_pr.append(f"so_pr LIKE '%{pr_num_m.group(1)}%'")
                ma_vt_pr_m = re.search(r"\b((?!20[12]\d[01]\d[0-3]\d)(?!17\d{8})[1-9]\d{7})\b", norm)
                if ma_vt_pr_m:
                    where_pr.append(f"ma_vt LIKE '%{ma_vt_pr_m.group(1)}%'")
                if any(k in norm for k in ("chua keo po", "chua po")):
                    where_pr.append("(vn_norm(chi_tiet_trang_thai) LIKE '%chua keo po%' OR vn_norm(chi_tiet_trang_thai) LIKE '%chua po%' OR sl_ve_chua_po > 0)")
                elif any(k in norm for k in ("da ve chua po", "ve chua po")):
                    where_pr.append("sl_ve_chua_po > 0")
                elif "chua ve" in norm:
                    where_pr.append("sl_chua_ve > 0")
                elif re.search(r"\btre\b", norm) and "di tre" not in norm:
                    where_pr.append("vn_norm(trang_thai) LIKE '%tre%'")
                elif "hoan thanh" in norm:
                    where_pr.append("vn_norm(trang_thai) LIKE '%hoan thanh%'")

                # Khớp người mua hàng / người đề nghị từ bảng thật v_theo_doi_pr
                ppl_res = self.data_engine.execute_readonly_sql(
                    "SELECT DISTINCT nguoi_mua_hang, nguoi_de_nghi FROM v_theo_doi_pr"
                )
                matched_pr_person = ""
                for pr_p in ppl_res.get("rows", []):
                    for col_p in ("nguoi_mua_hang", "nguoi_de_nghi"):
                        raw_p = str(pr_p.get(col_p) or "").strip()
                        if not raw_p:
                            continue
                        p_norm = strip_accents(raw_p)
                        p_parts = p_norm.split()
                        tail2 = " ".join(p_parts[-2:]) if len(p_parts) >= 2 else p_norm
                        if (len(p_norm) >= 4 and p_norm in norm) or (len(tail2) >= 5 and tail2 in norm):
                            matched_pr_person = p_norm
                            break
                    if matched_pr_person:
                        break
                if matched_pr_person:
                    safe_p = matched_pr_person.replace("'", "''")
                    where_pr.append(f"(vn_norm(nguoi_mua_hang) LIKE '%{safe_p}%' OR vn_norm(nguoi_de_nghi) LIKE '%{safe_p}%')")
                elif len(where_pr) == 1:
                    # Lọc theo vật tư / dự án nếu có từ khóa đặc thù (VD: "PR đá cắt", "PR cọ lăn sơn")
                    pr_kw = self._clean_keyword(
                        re.sub(r"\b(theo doi pr|so pr|pr|de nghi mua hang|de nghi mua|mua hang|tinh hinh|tong hop|danh sach|nao|nhung|gom|dang|mua|nguoi mua hang|trang thai)\b", " ", norm)
                    )
                    if pr_kw and len(pr_kw) >= 2 and not re.fullmatch(r"\d{1,4}", pr_kw):
                        for tok_pr in pr_kw.split()[:3]:
                            safe_t = tok_pr.replace("'", "''")
                            where_pr.append(f"_search_norm LIKE '%{safe_t}%'")

                pr_res = self.data_engine.execute_readonly_sql(
                    f"SELECT {pr_cols} FROM v_theo_doi_pr WHERE {' AND '.join(where_pr)} ORDER BY stt ASC, ngay_pr DESC LIMIT 80"
                )
                if pr_res.get("returned_rows", 0) == 0 and len(where_pr) > 1:
                    pr_res = self.data_engine.execute_readonly_sql(
                        f"SELECT {pr_cols} FROM v_theo_doi_pr ORDER BY stt ASC, ngay_pr DESC LIMIT 80"
                    )
                pr_rows = pr_res.get("rows", [])
                if pr_rows:
                    n_done = sum(1 for r in pr_rows if "hoan thanh" in strip_accents(str(r.get("trang_thai") or "")))
                    n_late = sum(1 for r in pr_rows if "tre" in strip_accents(str(r.get("trang_thai") or "")))
                    pr_payload = {
                        "tong_so_dong": len(pr_rows),
                        "so_hoan_thanh": n_done,
                        "so_tre": n_late,
                        "danh_sach_pr": pr_rows,
                    }
                    tr_pr = {
                        "tool": "execute_readonly_sql",
                        "label": "📝 Tra cứu Theo dõi PR (v_theo_doi_pr)",
                        "arguments": {"view": "v_theo_doi_pr", "so_pr": pr_num_m.group(1) if pr_num_m else "", "person": matched_pr_person},
                        "summary": f"⚡ Theo dõi PR (v_theo_doi_pr): {len(pr_rows)} dòng ({n_done} Hoàn thành / {n_late} Trễ)",
                    }
                    return (
                        f"[DỮ LIỆU ĐÃ TRÍCH XUẤT TỨC THÌ TỪ HỆ THỐNG]\n"
                        f"[Dữ liệu Theo dõi Đề nghị mua hàng PR (`v_theo_doi_pr` — Google Sheet Kho VTP, tab `theo dõi PR`) — nêu rõ Số PR, Ngày PR, Dự án, Mã/Tên VT, Batch, SL PR, SL về chưa PO, SL đã nhập kho, SL chưa về, Người ĐN, Người mua hàng, Trạng thái & Chi tiết trạng thái]:\n"
                        f"{self._dump_compact(pr_payload, max_list=60)}\n\n"
                        f"[CÂU HỎI CỦA NGƯỜI DÙNG]\n{message}",
                        [tr_pr],
                    )
            except Exception:
                pass

        # Khớp tên nhân sự PHÒNG KHO một lần dùng chung cho Tăng ca / Vân tay / Kế hoạch tuần / Hồ sơ NS
        # Bật nhận diện tên gọi 1 từ (VD: "Hải", "Kiệt", "Huy", "Đức") khi câu hỏi thuộc ngữ cảnh nhân sự/chấm công/tăng ca/kế hoạch tuần!
        matched_pk_staff_list = self._match_pk_staff_names(
            norm,
            raw_message=message,
            allow_single_token=is_hr_attendance_intent,
        )
        matched_pk_staff = matched_pk_staff_list[0] if len(matched_pk_staff_list) == 1 else ""

        # 3. Lịch sử Tăng ca & Đối chiếu ĐK vs Thực tế (View v_tang_ca) -> trích xuất tức thì < 5ms
        if (any(k in norm for k in ("tang ca", "lam them gio", "overtime")) or re.search(r"\bot\b", norm)) and self._has_sqlite_object("v_tang_ca"):
            where_ot = ["1=1"]
            m_dmy_ot = re.search(r"\b(\d{1,2})[./-](\d{1,2})(?:[./-](20\d{2}|\d{2}))?\b", norm)
            ot_limit = 60 if matched_pk_staff_list else 40
            m_ndays_ot = re.search(r"\b(\d{1,2})\s*ngay\s*(?:gan day|qua|vua qua|gan nhat)\b", norm)
            if m_dmy_ot:
                dd_o, mm_o = int(m_dmy_ot.group(1)), int(m_dmy_ot.group(2))
                if m_dmy_ot.group(3):
                    yy_r = int(m_dmy_ot.group(3))
                    yy_o = 2000 + yy_r if yy_r < 100 else yy_r
                else:
                    yy_o = dt.date.today().year
                if 1 <= mm_o <= 12 and 1 <= dd_o <= 31:
                    where_ot.append(f"ngay = '{yy_o:04d}-{mm_o:02d}-{dd_o:02d}'")
            elif "hom qua" in norm:
                where_ot.append(f"ngay = '{(dt.date.today() - dt.timedelta(days=1)).isoformat()}'")
            elif "hom nay" in norm:
                where_ot.append(f"ngay = '{dt.date.today().isoformat()}'")
            elif self._extract_short_day_iso(norm):
                where_ot.append(f"ngay = '{self._extract_short_day_iso(norm)}'")
            elif m_ndays_ot and matched_pk_staff:
                ot_limit = max(1, min(31, int(m_ndays_ot.group(1))))
            else:
                m_mo = re.search(r"(?:thang\s*|(?<![a-z0-9])t)(\d{1,2})(?:\s*(?:[/-]|nam\s*)(20\d{2}|\d{2}))?\b", norm)
                if m_mo and 1 <= int(m_mo.group(1)) <= 12:
                    mm_o = int(m_mo.group(1))
                    yy_o = (2000 + int(m_mo.group(2)) if int(m_mo.group(2)) < 100 else int(m_mo.group(2))) if m_mo.group(2) else dt.date.today().year
                    where_ot.append(f"ngay LIKE '{yy_o:04d}-{mm_o:02d}%'")
                elif "thang nay" in norm:
                    td = dt.date.today()
                    where_ot.append(f"ngay LIKE '{td.year:04d}-{td.month:02d}%'")
                elif "thang truoc" in norm:
                    pm = dt.date.today().replace(day=1) - dt.timedelta(days=1)
                    where_ot.append(f"ngay LIKE '{pm.year:04d}-{pm.month:02d}%'")

            if "van phong" in norm:
                where_ot.append("nhom_cham_cong = 'van_phong'")
            elif any(k in norm for k in ("truc tiep", "cong nhan", "phu kho", "xe nang")):
                where_ot.append("nhom_cham_cong = 'truc_tiep'")

            if matched_pk_staff_list:
                or_clause = " OR ".join(f"vn_norm(ho_ten) LIKE '%{st.replace(chr(39), chr(39)*2)}%'" for st in matched_pk_staff_list)
                where_ot.append(f"({or_clause})")

            ot_sql = (
                "SELECT ngay, ma_nv, ho_ten, vi_tri, nhom_cham_cong, so_phieu, khung_tc_dk, ly_do, "
                "check_in, check_out, cac_luot_quet, gio_tc_dk, gio_tc_thuc_te, chenh_lech_tc, "
                "trang_thai_tang_ca, trang_thai_cham_cong, nguon_du_lieu "
                f"FROM v_tang_ca WHERE {' AND '.join(where_ot)} ORDER BY ngay DESC, ho_ten LIMIT {ot_limit}"
            )
            try:
                ot_res = self.data_engine.execute_readonly_sql(ot_sql)
                if ot_res.get("returned_rows", 0) > 0:
                    traces.append({
                        "tool": "query_overtime",
                        "label": "⏰ Đối chiếu Tăng ca ĐK & Thực tế (v_tang_ca)",
                        "arguments": {"view": "v_tang_ca", "staff": ", ".join(matched_pk_staff_list)},
                        "summary": f"⚡ Tăng ca (v_tang_ca): {ot_res.get('returned_rows', 0)} lượt",
                    })
                    blocks.append(
                        "[Dữ liệu Tăng ca PHÒNG KHO từ `v_tang_ca` — BẮT BUỘC hiển thị SONG SONG 2 cột `Giờ TC ĐK` (`gio_tc_dk`) và `Giờ TC Thực tế` (`gio_tc_thuc_te`) kèm `trang_thai_tang_ca` & `ly_do`]:\n"
                        f"{self._dump_compact(ot_res.get('rows', []), max_list=60)}"
                    )
            except Exception:
                pass

        # 3a0. Báo cáo đi làm hằng ngày TRƯỚC KHI có vân tay (View v_diem_danh từ Google Sheet tab ChamCong)
        used_diem_danh = False
        dd_has_cong_viec = False
        is_explicit_fingerprint_or_ot = (
            any(k in norm for k in ("van tay", "cham cong", "quet the", "check in", "check out", "checkin", "checkout", "di tre", "ve som", "tang ca", "lam them gio", "overtime"))
            or bool(re.search(r"\bot\b", norm))
        )
        is_weekly_plan_early = any(k in norm for k in ("ke hoach tuan", "ke hoach cong viec", "ke hoach lam viec", "bao cao tuan", "cong viec tuan", "tuan nay lam gi", "lam gi tuan nay", "co lich gi", "lich tuan", "lich lam viec"))
        is_diem_danh_support_q = any(
            k in norm for k in (
                "diem danh", "bao cao di lam", "lam thay", "ai lam thay", "lam thay ai",
                "ai ho tro", "ho tro ai", "nguoi ho tro", "ho tro cong viec",
            )
        )
        is_reverse_support_q = any(k in norm for k in ("lam thay ai", "ho tro ai"))
        is_diem_danh_task_q = (
            is_diem_danh_support_q
            or any(k in norm for k in (
                "lam viec gi", "hom nay lam gi", "lam gi hom nay", "ai dang lai", "ai lai xe nang",
                "ai soan", "ai don ve sinh", "ai ve sinh", "ai kiem ke", "ai nhap lieu", "ai boc xep",
                "cong viec hom nay", "cong viec ngay", "phan cong",
            ))
            or bool(re.search(r"\b(?:ngay\s+\d{1,2}|\d{1,2}[./-]\d{1,2}|hom nay|hom qua).{0,25}lam gi\b", norm))
            or (bool(matched_pk_staff_list) and any(k in norm for k in ("hom nay lam gi", "lam gi", "nghi may ngay", "ngi may ngay", "co di lam", "co nghi", "co ngi", "nghi thi ai", "nghi ai")))
        )
        is_diem_danh_presence_q = any(
            k in norm for k in (
                "diem danh", "diem danh sang", "bao cao di lam", "bao cao sang", "bao nhieu nguoi nghi", "bao nhieu nguoi ngi", "may nguoi nghi", "may nguoi ngi",
                "ai nghi", "ai ngi", "co ai nghi", "co ai ngi", "nghi may ngay", "ngi may ngay",
                "co nghi", "co ngi", "co di lam", "ai vang", "vang mat",
                "ly do nghi", "nghi vi", "nghi ly do", "vi sao nghi", "tai sao nghi", "sao nghi", "nghi lam",
                "bao nhieu nguoi di lam", "may nguoi di lam", "bao nhieu nguoi di la", "may nguoi di la", "ai di lam", "ai di la",
            )
        )
        is_diem_danh_q = (
            not is_explicit_fingerprint_or_ot
            and not is_weekly_plan_early
            and not is_doc_intent
            and (is_diem_danh_task_q or is_diem_danh_presence_q)
        )
        if is_diem_danh_q and self._has_sqlite_object("v_diem_danh"):
            try:
                cnt_dd_res = self.data_engine.execute_readonly_sql("SELECT COUNT(*) AS cnt FROM v_diem_danh")
                total_dd_rows = int(((cnt_dd_res.get("rows") or [{}])[0] or {}).get("cnt") or 0)
            except Exception:
                total_dd_rows = 0
            if total_dd_rows > 0:
                vn_today = dt.datetime.now(dt.timezone(dt.timedelta(hours=7))).date()
                where_dd = ["1=1"]
                dd_exact_date = ""
                dd_is_period = False
                dd_has_explicit_date = True
                m_dmy_dd = re.search(r"\b(\d{1,2})[./-](\d{1,2})(?:[./-](20\d{2}|\d{2}))?\b", norm)
                if m_dmy_dd:
                    dd_d, mm_d = int(m_dmy_dd.group(1)), int(m_dmy_dd.group(2))
                    yy_d = (2000 + int(m_dmy_dd.group(3)) if int(m_dmy_dd.group(3)) < 100 else int(m_dmy_dd.group(3))) if m_dmy_dd.group(3) else vn_today.year
                    if 1 <= mm_d <= 12 and 1 <= dd_d <= 31:
                        dd_exact_date = f"{yy_d:04d}-{mm_d:02d}-{dd_d:02d}"
                        where_dd.append(f"ngay = '{dd_exact_date}'")
                elif "hom qua" in norm:
                    dd_exact_date = (vn_today - dt.timedelta(days=1)).isoformat()
                    where_dd.append(f"ngay = '{dd_exact_date}'")
                elif "hom nay" in norm:
                    dd_exact_date = vn_today.isoformat()
                    where_dd.append(f"ngay = '{dd_exact_date}'")
                elif self._extract_short_day_iso(norm):
                    dd_exact_date = self._extract_short_day_iso(norm)
                    where_dd.append(f"ngay = '{dd_exact_date}'")
                elif re.search(r"\b(?:thu\s*[2-7]|thu\s*(?:hai|ba|tu|nam|sau|bay)|chu\s*nhat)\b", norm):
                    wd_map = {
                        "2": 0, "hai": 0, "3": 1, "ba": 1, "4": 2, "tu": 2,
                        "5": 3, "nam": 3, "6": 4, "sau": 4, "7": 5, "bay": 5, "chu nhat": 6,
                    }
                    m_wd = re.search(r"\b(?:thu\s*([2-7]|hai|ba|tu|nam|sau|bay)|(chu\s*nhat))\b", norm)
                    if m_wd:
                        wd_key = "chu nhat" if m_wd.group(2) else m_wd.group(1)
                        target_wd = wd_map.get(wd_key, vn_today.weekday())
                        mon_cur = vn_today - dt.timedelta(days=vn_today.weekday())
                        target_d = mon_cur + dt.timedelta(days=target_wd)
                        if target_d > vn_today:
                            target_d -= dt.timedelta(days=7)
                        dd_exact_date = target_d.isoformat()
                        where_dd.append(f"ngay = '{dd_exact_date}'")
                elif "tuan nay" in norm:
                    dd_is_period = True
                    mon_d = vn_today - dt.timedelta(days=vn_today.weekday())
                    where_dd.append(f"ngay >= '{mon_d.isoformat()}' AND ngay <= '{vn_today.isoformat()}'")
                elif "tuan truoc" in norm:
                    dd_is_period = True
                    mon_p = vn_today - dt.timedelta(days=vn_today.weekday() + 7)
                    sun_p = mon_p + dt.timedelta(days=6)
                    where_dd.append(f"ngay >= '{mon_p.isoformat()}' AND ngay <= '{sun_p.isoformat()}'")
                elif "thang nay" in norm:
                    dd_is_period = True
                    where_dd.append(f"ngay LIKE '{vn_today.year:04d}-{vn_today.month:02d}%'")
                elif "thang truoc" in norm:
                    dd_is_period = True
                    pm_d = vn_today.replace(day=1) - dt.timedelta(days=1)
                    where_dd.append(f"ngay LIKE '{pm_d.year:04d}-{pm_d.month:02d}%'")
                else:
                    m_mo_dd = re.search(r"(?:thang\s*|(?<![a-z0-9])t)(\d{1,2})(?:\s*(?:[/-]|nam\s*)(20\d{2}|\d{2}))?\b", norm)
                    if m_mo_dd and 1 <= int(m_mo_dd.group(1)) <= 12:
                        dd_is_period = True
                        mm_d = int(m_mo_dd.group(1))
                        yy_d = (2000 + int(m_mo_dd.group(2)) if int(m_mo_dd.group(2)) < 100 else int(m_mo_dd.group(2))) if m_mo_dd.group(2) else vn_today.year
                        where_dd.append(f"ngay LIKE '{yy_d:04d}-{mm_d:02d}%'")
                    else:
                        # Không nêu ngày cụ thể (VD: "Tài nghỉ thì ai làm thay", "huypn hỗ trợ ai", "ai đang lái xe nâng") -> lấy ngày mới nhất có điểm danh
                        dd_has_explicit_date = False
                        dd_exact_date = vn_today.isoformat()
                        where_dd.append(f"ngay = '{dd_exact_date}'")

                # Quy tắc ưu tiên: Nếu ngày hỏi ĐÃ CÓ VÂN TAY chính thức (và không hỏi đích danh người hỗ trợ/làm thay/điểm danh) -> nhường cho v_cham_cong_van_tay (+ đối chiếu ngắn v_diem_danh)!
                fp_has_exact_date = False
                if dd_exact_date and not is_diem_danh_support_q and self._has_sqlite_object("v_cham_cong_van_tay"):
                    try:
                        fp_chk = self.data_engine.execute_readonly_sql(
                            f"SELECT COUNT(*) AS cnt FROM v_cham_cong_van_tay WHERE ngay = '{dd_exact_date}'"
                        )
                        fp_has_exact_date = int(((fp_chk.get("rows") or [{}])[0] or {}).get("cnt") or 0) > 0
                    except Exception:
                        fp_has_exact_date = False

                if not fp_has_exact_date:
                    if matched_pk_staff_list and not is_reverse_support_q:
                        or_dd = " OR ".join(f"vn_norm(ho_ten) LIKE '%{st.replace(chr(39), chr(39)*2)}%'" for st in matched_pk_staff_list)
                        where_dd.append(f"({or_dd})")

                    # Lọc công việc cụ thể nếu hỏi "ai đang lái xe nâng", "ai soạn cấp thép", "ai dọn vệ sinh"
                    dd_task_kw = ""
                    for tk in ("xe nang", "soan cap thep", "soan cap", "don ve sinh", "ve sinh", "nhap lieu", "kiem ke", "boc xep"):
                        if tk in norm:
                            dd_task_kw = tk
                            break

                    # Tự thích ứng nếu bảng cũ chưa có cột nguoi_ho_tro
                    dd_cols = "ngay, ma_nv, ho_ten, vi_tri, bo_phan, nhom_cham_cong, trang_thai, nguoi_ho_tro, cong_viec, ghi_chu"
                    dd_sql = f"SELECT {dd_cols} FROM v_diem_danh WHERE {' AND '.join(where_dd)} ORDER BY ngay DESC, ho_ten LIMIT 80"
                    dd_res = self.data_engine.execute_readonly_sql(dd_sql)
                    if dd_res.get("error") and "nguoi_ho_tro" in str(dd_res.get("error")):
                        dd_cols = "ngay, ma_nv, ho_ten, vi_tri, bo_phan, nhom_cham_cong, trang_thai, '' AS nguoi_ho_tro, cong_viec, ghi_chu"
                        dd_res = self.data_engine.execute_readonly_sql(
                            f"SELECT {dd_cols} FROM v_diem_danh WHERE {' AND '.join(where_dd)} ORDER BY ngay DESC, ho_ten LIMIT 80"
                        )
                    dd_used_fallback = False
                    dd_eff_date = dd_exact_date
                    # Nếu hỏi về người hỗ trợ / làm thay mà KHÔNG chỉ định ngày cụ thể và ngày hôm nay chưa điền cột nguoi_ho_tro -> tự động lấy thêm ngày gần nhất có dữ liệu nguoi_ho_tro!
                    if is_diem_danh_support_q and not dd_has_explicit_date:
                        cur_rows_chk = dd_res.get("rows", []) if dd_res.get("returned_rows", 0) > 0 else []
                        has_any_support_val = any(str(r.get("nguoi_ho_tro") or "").strip() for r in cur_rows_chk)
                        if is_reverse_support_q or not has_any_support_val:
                            fb_sup_w = [w for w in where_dd if not w.startswith("ngay =")]
                            fb_sup_w.append("TRIM(COALESCE(nguoi_ho_tro, '')) != ''")
                            sup_res = self.data_engine.execute_readonly_sql(
                                f"SELECT {dd_cols} FROM v_diem_danh WHERE {' AND '.join(fb_sup_w)} ORDER BY ngay DESC, ho_ten LIMIT 40"
                            )
                            sup_rows = sup_res.get("rows", []) if not sup_res.get("error") else []
                            if sup_rows:
                                # Gộp dòng hôm nay + dòng có người hỗ trợ gần nhất (không trùng (ngay, ma_nv))
                                seen_dd = {(str(r.get("ngay")), str(r.get("ma_nv"))) for r in cur_rows_chk}
                                merged_dd = list(cur_rows_chk)
                                for sr in sup_rows:
                                    k_sr = (str(sr.get("ngay")), str(sr.get("ma_nv")))
                                    if k_sr not in seen_dd:
                                        merged_dd.append(sr)
                                        seen_dd.add(k_sr)
                                dd_res = {"returned_rows": len(merged_dd), "rows": merged_dd}
                    if dd_res.get("returned_rows", 0) == 0 and dd_exact_date:
                        dd_used_fallback = True
                        fb_dd_w = [w for w in where_dd if not w.startswith("ngay =")]
                        max_dd_res = self.data_engine.execute_readonly_sql(
                            f"SELECT MAX(ngay) AS max_ngay FROM v_diem_danh WHERE {' AND '.join(fb_dd_w)}"
                        )
                        max_dd_rows = max_dd_res.get("rows", [])
                        latest_dd = str((max_dd_rows[0] or {}).get("max_ngay") or "").strip() if max_dd_rows else ""
                        if latest_dd:
                            dd_eff_date = latest_dd
                            latest_dd_cond = f"ngay = '{latest_dd}'"
                            dd_res = self.data_engine.execute_readonly_sql(
                                f"SELECT {dd_cols} FROM v_diem_danh WHERE {' AND '.join(fb_dd_w + [latest_dd_cond])} ORDER BY ho_ten LIMIT 80"
                            )
                    if dd_res.get("returned_rows", 0) > 0:
                        used_diem_danh = True
                        dd_rows = dd_res.get("rows", [])
                        dd_has_cong_viec = any(str(r.get("cong_viec") or "").strip() for r in dd_rows)
                        present_dd = [r for r in dd_rows if str(r.get("trang_thai") or "").strip() == "Đi làm"]
                        absent_dd = [r for r in dd_rows if str(r.get("trang_thai") or "").strip() != "Đi làm"]
                        task_matched_dd = [
                            r for r in dd_rows
                            if dd_task_kw and dd_task_kw in strip_accents(f"{r.get('cong_viec') or ''} {r.get('nguoi_ho_tro') or ''} {r.get('ghi_chu') or ''}")
                        ] if dd_task_kw else []
                        unlisted_dd: list[dict[str, Any]] = []
                        if dd_eff_date and not dd_is_period and not matched_pk_staff_list and self._has_sqlite_object("hr_nhan_su"):
                            ul_res = self.data_engine.execute_readonly_sql(
                                "SELECT ma_nv, ho_ten, vi_tri, bo_phan, trang_thai_cv, ly_do_nghi_viec "
                                f"FROM hr_nhan_su WHERE ma_nv NOT IN (SELECT ma_nv FROM v_diem_danh WHERE ngay = '{dd_eff_date}') ORDER BY stt LIMIT 50"
                            )
                            unlisted_dd = ul_res.get("rows", [])
                        dd_payload: dict[str, Any] = {
                            "ngay_yeu_cau": dd_exact_date or ("theo kỳ" if dd_is_period else dd_eff_date),
                            "ngay_du_lieu": dd_eff_date,
                            "da_chuyen_ve_ngay_moi_nhat": dd_used_fallback,
                            "ghi_chu_cap_nhat": (
                                f"Chưa có dữ liệu báo cáo đi làm cho ngày {dd_exact_date}; đang hiển thị báo cáo đi làm ĐẦY ĐỦ của ngày gần nhất ({dd_eff_date})."
                                if dd_used_fallback and dd_exact_date
                                else f"Báo cáo đi làm hằng ngày (trước khi có vân tay) từ Google Sheet tab ChamCong ngày {dd_eff_date or 'trong kỳ'}."
                            ),
                            "tong_ban_ghi": len(dd_rows),
                            "so_di_lam": len(present_dd),
                            "so_nghi": len(absent_dd),
                            "danh_sach_nghi": [
                                {
                                    "ngay": r.get("ngay"),
                                    "ma_nv": r.get("ma_nv"),
                                    "ho_ten": r.get("ho_ten"),
                                    "vi_tri": r.get("vi_tri"),
                                    "ly_do_nghi": r.get("ghi_chu"),
                                    "nguoi_ho_tro": r.get("nguoi_ho_tro"),
                                }
                                for r in absent_dd
                            ],
                            "danh_sach_chi_tiet": dd_rows,
                        }
                        if task_matched_dd:
                            dd_payload["loc_theo_cong_viec"] = {"tu_khoa": dd_task_kw, "so_nguoi": len(task_matched_dd), "danh_sach": task_matched_dd}
                        if unlisted_dd:
                            dd_payload["chua_co_dong_diem_danh_trong_24_nv"] = unlisted_dd
                        traces.append({
                            "tool": "execute_readonly_sql",
                            "label": "📋 Báo cáo đi làm hằng ngày (v_diem_danh)",
                            "arguments": {"view": "v_diem_danh", "date": dd_eff_date, "staff": ", ".join(matched_pk_staff_list), "task": dd_task_kw},
                            "summary": f"⚡ Báo cáo đi làm ({dd_eff_date or 'trong kỳ'}): {len(present_dd)} Đi làm / {len(absent_dd)} Nghỉ (tổng {len(dd_rows)} dòng)",
                        })
                        blocks.append(
                            "[Dữ liệu Báo cáo đi làm hằng ngày TRƯỚC KHI có vân tay (`v_diem_danh` — Google Sheet tab `ChamCong`) — TRẢ LỜI GỌN RÕ ĐÚNG YÊU CẦU: số đi làm, số nghỉ, **tên từng người nghỉ + lý do (`ly_do_nghi`/`ghi_chu`) + người hỗ trợ làm thay (`nguoi_ho_tro`)**; nếu chuyển về ngày gần nhất phải nêu rõ]:\n"
                            f"{self._dump_compact(dd_payload, max_list=60)}"
                        )

        # 3a. Chấm công Vân tay / Giờ đi làm / Có mặt & Vắng mặt theo ngày (View v_cham_cong_van_tay v2.2.0 + đối chiếu hr_nhan_su 24 người)
        is_overtime_only_q = (any(k in norm for k in ("tang ca", "lam them gio", "overtime")) or bool(re.search(r"\bot\b", norm))) and not any(
            k in norm for k in ("van tay", "cham cong", "di lam", "di tre", "ve som", "co mat", "vang", "khong di")
        )
        is_attendance_direct_q = any(
            k in norm for k in ("van tay", "quet the", "check in", "check out", "checkin", "checkout", "di lam", "di tre", "ve som", "cham cong", "co mat", "vang mat", "ai vang", "ai nghi", "ai ngi", "khong di lam", "nghi khong di")
        ) or bool(re.search(r"\bdi la\b", norm))
        is_date_staff_presence_q = (
            has_date_or_month
            and not is_overtime_only_q
            and any(k in norm for k in ("nhan vien", "nhan su", "bao nhieu nguoi", "gom nhung ai", "vang", "nghi", "ngi"))
        )
        if not used_diem_danh and (is_attendance_direct_q or is_date_staff_presence_q) and self._has_sqlite_object("v_cham_cong_van_tay"):
            where_vt = ["1=1"]
            vt_limit = 60
            exact_date_iso = ""
            m_ndays_vt = re.search(r"\b(\d{1,2})\s*ngay\s*(?:gan day|qua|vua qua|gan nhat)\b", norm)
            m_dmy_vt = re.search(r"\b(\d{1,2})[./-](\d{1,2})(?:[./-](20\d{2}|\d{2}))?\b", norm)
            if m_dmy_vt:
                dd_v, mm_v = int(m_dmy_vt.group(1)), int(m_dmy_vt.group(2))
                yy_v = (2000 + int(m_dmy_vt.group(3)) if int(m_dmy_vt.group(3)) < 100 else int(m_dmy_vt.group(3))) if m_dmy_vt.group(3) else dt.date.today().year
                if 1 <= mm_v <= 12 and 1 <= dd_v <= 31:
                    exact_date_iso = f"{yy_v:04d}-{mm_v:02d}-{dd_v:02d}"
                    where_vt.append(f"ngay = '{exact_date_iso}'")
            elif "hom qua" in norm:
                exact_date_iso = (dt.date.today() - dt.timedelta(days=1)).isoformat()
                where_vt.append(f"ngay = '{exact_date_iso}'")
            elif "hom nay" in norm:
                exact_date_iso = dt.date.today().isoformat()
                where_vt.append(f"ngay = '{exact_date_iso}'")
            elif self._extract_short_day_iso(norm):
                exact_date_iso = self._extract_short_day_iso(norm)
                where_vt.append(f"ngay = '{exact_date_iso}'")
            elif m_ndays_vt and matched_pk_staff:
                vt_limit = max(1, min(31, int(m_ndays_vt.group(1))))
            elif "thang nay" in norm:
                td = dt.date.today()
                where_vt.append(f"ngay LIKE '{td.year:04d}-{td.month:02d}%'")
            elif "thang truoc" in norm:
                pm = dt.date.today().replace(day=1) - dt.timedelta(days=1)
                where_vt.append(f"ngay LIKE '{pm.year:04d}-{pm.month:02d}%'")
            else:
                m_mo_vt = re.search(r"(?:thang\s*|(?<![a-z0-9])t)(\d{1,2})(?:\s*(?:[/-]|nam\s*)(20\d{2}|\d{2}))?\b", norm)
                if m_mo_vt and 1 <= int(m_mo_vt.group(1)) <= 12:
                    mm_v = int(m_mo_vt.group(1))
                    yy_v = (2000 + int(m_mo_vt.group(2)) if int(m_mo_vt.group(2)) < 100 else int(m_mo_vt.group(2))) if m_mo_vt.group(2) else dt.date.today().year
                    where_vt.append(f"ngay LIKE '{yy_v:04d}-{mm_v:02d}%'")
            if "van phong" in norm:
                where_vt.append("nhom_cham_cong = 'van_phong'")
            elif any(k in norm for k in ("truc tiep", "cong nhan", "phu kho", "xe nang")):
                where_vt.append("nhom_cham_cong = 'truc_tiep'")

            if matched_pk_staff_list:
                vt_name_kw = ", ".join(matched_pk_staff_list)
                or_clause = " OR ".join(f"vn_norm(ho_ten) LIKE '%{st.replace(chr(39), chr(39)*2)}%'" for st in matched_pk_staff_list)
                where_vt.append(f"({or_clause})")
            else:
                vt_name_kw = ""

            vt_cols = (
                "ngay, ma_nv, ho_ten, bo_phan, vi_tri, nhom_cham_cong, check_in, vao_sang, ra_trua, vao_chieu, ra_chieu, "
                "check_out, cac_luot_quet, trang_thai_cham_cong, gio_tc_dk, gio_tc_thuc_te, chenh_lech_tc, khung_tc_dk, trang_thai_tang_ca, noi_dung_tc"
            )
            vt_sql = f"SELECT {vt_cols} FROM v_cham_cong_van_tay WHERE {' AND '.join(where_vt)} ORDER BY ngay DESC, ho_ten LIMIT {vt_limit}"
            vt_res = self.data_engine.execute_readonly_sql(vt_sql)
            # Nếu hỏi hôm qua/hôm nay mà chưa có dữ liệu máy quẹt ngày đó, fallback về ĐÚNG ngày cập nhật mới nhất (MAX(ngay)) và vẫn đối chiếu đủ 24 nhân sự!
            used_fallback_date = False
            effective_date_iso = exact_date_iso
            if vt_res.get("returned_rows", 0) == 0 and len(where_vt) > 1:
                used_fallback_date = True
                fallback_w = [w for w in where_vt if not w.startswith("ngay =")]
                if exact_date_iso and not matched_pk_staff:
                    max_d_res = self.data_engine.execute_readonly_sql(
                        f"SELECT MAX(ngay) AS max_ngay FROM v_cham_cong_van_tay WHERE {' AND '.join(fallback_w)}"
                    )
                    max_d_rows = max_d_res.get("rows", [])
                    latest_ngay = str((max_d_rows[0] or {}).get("max_ngay") or "").strip() if max_d_rows else ""
                    if latest_ngay:
                        effective_date_iso = latest_ngay
                        latest_cond = f"ngay = '{latest_ngay}'"
                        vt_res = self.data_engine.execute_readonly_sql(
                            f"SELECT {vt_cols} FROM v_cham_cong_van_tay WHERE {' AND '.join(fallback_w + [latest_cond])} ORDER BY ho_ten LIMIT 60"
                        )
                if vt_res.get("returned_rows", 0) == 0:
                    vt_res = self.data_engine.execute_readonly_sql(
                        f"SELECT {vt_cols} FROM v_cham_cong_van_tay WHERE {' AND '.join(fallback_w)} ORDER BY ngay DESC, ho_ten LIMIT 50"
                    )
            if vt_res.get("returned_rows", 0) > 0:
                present_rows = vt_res.get("rows", [])
                absent_rows: list[dict[str, Any]] = []
                is_full_dept_day = bool(effective_date_iso and not matched_pk_staff and self._has_sqlite_object("hr_nhan_su"))
                if is_full_dept_day:
                    abs_w = [f"ma_nv NOT IN (SELECT ma_nv FROM v_cham_cong_van_tay WHERE ngay = '{effective_date_iso}')"]
                    if "nhom_cham_cong = 'van_phong'" in where_vt:
                        abs_w.append("nhom_cham_cong = 'van_phong'")
                    elif "nhom_cham_cong = 'truc_tiep'" in where_vt:
                        abs_w.append("nhom_cham_cong = 'truc_tiep'")
                    abs_res = self.data_engine.execute_readonly_sql(
                        "SELECT ma_nv, ho_ten, bo_phan, vi_tri, nhom_cham_cong, trang_thai_cv, ly_do_nghi_viec "
                        f"FROM hr_nhan_su WHERE {' AND '.join(abs_w)} ORDER BY stt LIMIT 50"
                    )
                    absent_rows = abs_res.get("rows", [])
                traces.append({
                    "tool": "execute_readonly_sql",
                    "label": "🖐️ Tra cứu Chấm công Vân tay (v_cham_cong_van_tay)",
                    "arguments": {"view": "v_cham_cong_van_tay", "staff": vt_name_kw, "date": effective_date_iso, "requested_date": exact_date_iso, "limit": vt_limit},
                    "summary": f"⚡ Vân tay PHÒNG KHO ({effective_date_iso or 'gần nhất'}): {len(present_rows)} có vân tay" + (f" / {len(absent_rows)} không có vân tay (tổng {len(present_rows) + len(absent_rows)} NV)" if is_full_dept_day else ""),
                })
                if is_full_dept_day:
                    day_payload = {
                        "ngay_yeu_cau": exact_date_iso,
                        "ngay": effective_date_iso,
                        "da_chuyen_ve_ngay_moi_nhat": used_fallback_date,
                        "ghi_chu_cap_nhat": (
                            f"Chưa có dữ liệu máy quẹt vân tay cho ngày {exact_date_iso}; đang hiển thị đối chiếu ĐẦY ĐỦ toàn bộ {len(present_rows) + len(absent_rows)} nhân sự Phòng Kho của ngày cập nhật gần nhất ({effective_date_iso})."
                            if used_fallback_date
                            else f"Dữ liệu máy quẹt vân tay ngày {effective_date_iso} đối chiếu đầy đủ {len(present_rows) + len(absent_rows)} nhân sự Phòng Kho."
                        ),
                        "tong_nhan_su_phong_kho": len(present_rows) + len(absent_rows),
                        "so_nguoi_co_van_tay": len(present_rows),
                        "so_nguoi_khong_co_van_tay": len(absent_rows),
                        "danh_sach_co_van_tay": present_rows,
                        "danh_sach_khong_co_van_tay": absent_rows,
                    }
                    # Nếu ngày này có cả báo cáo đi làm (v_diem_danh), đính kèm đối chiếu ngắn (lệch báo nghỉ/đi làm + người hỗ trợ)
                    if self._has_sqlite_object("v_diem_danh"):
                        try:
                            xc_res = self.data_engine.execute_readonly_sql(
                                f"SELECT ma_nv, ho_ten, trang_thai, nguoi_ho_tro, ghi_chu FROM v_diem_danh WHERE ngay = '{effective_date_iso}' LIMIT 50"
                            )
                            xc_rows = xc_res.get("rows", []) if not xc_res.get("error") else []
                            if xc_rows:
                                fp_ids = {str(r.get("ma_nv") or "").strip() for r in present_rows}
                                mismatches = []
                                leave_support = []
                                for xr in xc_rows:
                                    xid = str(xr.get("ma_nv") or "").strip()
                                    xst = str(xr.get("trang_thai") or "").strip()
                                    has_fp = xid in fp_ids
                                    if xst != "Đi làm":
                                        leave_support.append({"ho_ten": xr.get("ho_ten"), "ly_do": xr.get("ghi_chu"), "nguoi_ho_tro": xr.get("nguoi_ho_tro")})
                                        if has_fp:
                                            mismatches.append(f"{xr.get('ho_ten')}: báo Nghỉ nhưng CÓ vân tay")
                                    elif not has_fp:
                                        mismatches.append(f"{xr.get('ho_ten')}: báo Đi làm nhưng KHÔNG có vân tay")
                                day_payload["doi_chieu_bao_cao_di_lam"] = {
                                    "so_dong_bao_cao": len(xc_rows),
                                    "diem_lech_voi_van_tay": mismatches,
                                    "thong_tin_nghi_va_nguoi_ho_tro": leave_support,
                                }
                                traces.append({
                                    "tool": "execute_readonly_sql",
                                    "label": "📋 Đối chiếu Báo cáo đi làm (v_diem_danh)",
                                    "arguments": {"view": "v_diem_danh", "date": effective_date_iso, "mode": "crosscheck"},
                                    "summary": f"⚡ Đối chiếu báo cáo đi làm ({effective_date_iso}): {len(xc_rows)} dòng, {len(mismatches)} điểm lệch",
                                })
                        except Exception:
                            pass
                    blocks.append(
                        f"[Tổng hợp Chấm công Vân tay ngày {effective_date_iso} đối chiếu đầy đủ {len(present_rows) + len(absent_rows)} nhân sự PHÒNG KHO (`v_cham_cong_van_tay` + `hr_nhan_su`) — BẮT BUỘC nêu rõ nếu ngày {exact_date_iso} chưa có dữ liệu vân tay, báo đúng tổng {len(present_rows) + len(absent_rows)} nhân sự, liệt kê ĐẦY ĐỦ 100% {len(present_rows)} người đi làm VÀ {len(absent_rows)} người không có vân tay kèm lý do như nghỉ thai sản]:\n"
                        f"{self._dump_compact(day_payload, max_list=60)}"
                    )
                else:
                    blocks.append(
                        "[Dữ liệu Chấm công Vân tay & Đối chiếu Tăng ca PHÒNG KHO (`v_cham_cong_van_tay`) — DÙNG ĐÚNG `trang_thai_cham_cong`, `trang_thai_tang_ca`, và HIỂN THỊ SONG SONG `Giờ TC ĐK` (`gio_tc_dk`) vs `Giờ TC Thực tế` (`gio_tc_thuc_te`)]:\n"
                        f"{self._dump_compact(present_rows, max_list=60)}"
                    )

        # 3a2. Kế hoạch Công việc Tuần (View v_ke_hoach_tuan — BẮT BUỘC lọc theo tab_nhan_su, KHÔNG lọc theo nguoi_phu_trach!)
        is_weekly_plan_q = (
            any(k in norm for k in ("ke hoach tuan", "ke hoach cong viec", "ke hoach lam viec", "bao cao tuan", "cong viec tuan", "lich tuan"))
            or (bool(matched_pk_staff) and any(k in norm for k in ("tuan nay lam gi", "lam gi tuan nay", "cong viec tuan nay", "viec tuan nay", "ke hoach", "co lich gi", "lich lam viec")))
            or (bool(matched_pk_staff) and "tuan nay" in norm and "lich" in norm)
            or (bool(matched_pk_staff) and any(k in norm for k in ("lam viec gi", "lam gi")) and not dd_has_cong_viec)
        )
        if is_weekly_plan_q and self._has_sqlite_object("v_ke_hoach_tuan"):
            w_kh = ["1=1"]
            if matched_pk_staff:
                safe_st = matched_pk_staff.replace("'", "''")
                w_kh.append(f"vn_norm(tab_nhan_su) LIKE '%{safe_st}%'")
            kh_limit = 40 if matched_pk_staff else 300
            kh_sql = (
                "SELECT tab_nhan_su, ma_nv, vi_tri, trang_thai_cv, tuan_bao_cao, ten_cong_viec, nguoi_phu_trach, "
                "nguoi_ho_tro, du_an, ngay_bat_dau, ngay_ket_thuc, so_ngay, trang_thai, tien_do_pct, trang_thai_ban_giao, con_lai_ngay, ghi_chu "
                f"FROM v_ke_hoach_tuan WHERE {' AND '.join(w_kh)} ORDER BY tab_nhan_su, ngay_bat_dau LIMIT {kh_limit}"
            )
            try:
                kh_res = self.data_engine.execute_readonly_sql(kh_sql)
                rows_kh = kh_res.get("rows", [])
                if matched_pk_staff:
                    traces.append({
                        "tool": "execute_readonly_sql",
                        "label": "📅 Tra cứu Kế hoạch Tuần (v_ke_hoach_tuan)",
                        "arguments": {"view": "v_ke_hoach_tuan", "tab_nhan_su": matched_pk_staff},
                        "summary": f"⚡ Kế hoạch tuần ({matched_pk_staff}): {len(rows_kh)} đầu việc",
                    })
                    if rows_kh:
                        blocks.append(
                            "[Dữ liệu Kế hoạch Công việc Tuần (`v_ke_hoach_tuan`, đã lọc chính xác theo `tab_nhan_su`)]:\n"
                            f"{self._dump_compact(rows_kh, max_list=40)}"
                        )
                    else:
                        tabs_res = self.data_engine.execute_readonly_sql(
                            "SELECT tab_nhan_su, COUNT(*) AS so_viec FROM v_ke_hoach_tuan GROUP BY tab_nhan_su ORDER BY so_viec DESC"
                        )
                        blocks.append(
                            f"[Kết quả lọc `v_ke_hoach_tuan` theo `tab_nhan_su` = '{matched_pk_staff}']: **0 đầu việc** (tab kế hoạch tuần của nhân sự này hiện đang trống, chưa nhập dữ liệu — tuyệt đối KHÔNG lấy việc từ tab của người khác). "
                            f"Các tab hiện đang có dữ liệu: {self._dump_compact(tabs_res.get('rows', []), max_list=15)}"
                        )
                elif rows_kh:
                    # Toàn phòng: tổng hợp ĐỦ 100% TẤT CẢ nhân sự (KHÔNG cắt cụt theo chữ cái!) + chọn cân bằng tối đa 3-4 việc/người
                    vn_today_kh = dt.datetime.now(dt.timezone(dt.timedelta(hours=7))).date()
                    wk_start_s = (vn_today_kh - dt.timedelta(days=vn_today_kh.weekday())).isoformat()
                    wk_end_s = (vn_today_kh - dt.timedelta(days=vn_today_kh.weekday()) + dt.timedelta(days=6)).isoformat()
                    by_staff: dict[str, list[dict[str, Any]]] = {}
                    for rk in rows_kh:
                        st_k = str(rk.get("tab_nhan_su") or "Khác").strip()
                        by_staff.setdefault(st_k, []).append(rk)

                    summary_by_staff: list[dict[str, Any]] = []
                    balanced_details: list[dict[str, Any]] = []
                    per_staff_cap = 3 if len(by_staff) >= 9 else 4

                    for st_name, st_rows in by_staff.items():
                        first_r = st_rows[0]
                        n_done = sum(1 for r in st_rows if "hoan thanh" in strip_accents(str(r.get("trang_thai") or "")))
                        n_doing = sum(1 for r in st_rows if "dang thuc hien" in strip_accents(str(r.get("trang_thai") or "")))
                        n_todo = sum(1 for r in st_rows if "chua bat dau" in strip_accents(str(r.get("trang_thai") or "")))
                        pcts = [float(r.get("tien_do_pct")) for r in st_rows if r.get("tien_do_pct") is not None]
                        avg_pct = round(sum(pcts) / len(pcts), 1) if pcts else 0.0
                        summary_by_staff.append({
                            "nhan_su": st_name,
                            "ma_nv": first_r.get("ma_nv"),
                            "vi_tri": first_r.get("vi_tri"),
                            "tuan_bao_cao": first_r.get("tuan_bao_cao"),
                            "tong_so_viec": len(st_rows),
                            "dang_thuc_hien": n_doing,
                            "hoan_thanh": n_done,
                            "chua_bat_dau": n_todo,
                            "tien_do_tb_pct": avg_pct,
                        })

                        def _task_rank(r: dict[str, Any]) -> tuple[int, str]:
                            nb = str(r.get("ngay_bat_dau") or "")[:10]
                            nk = str(r.get("ngay_ket_thuc") or nb)[:10]
                            in_this_week = 0 if (nb and ((wk_start_s <= nb <= wk_end_s) or (nk and nb <= wk_end_s and nk >= wk_start_s))) else 1
                            return (in_this_week, nb or "9999-99-99")

                        picked = sorted(st_rows, key=_task_rank)[:per_staff_cap]
                        for pr in picked:
                            balanced_details.append({
                                "nhan_su": st_name,
                                "ma_nv": pr.get("ma_nv"),
                                "ngay_bat_dau": pr.get("ngay_bat_dau"),
                                "ngay_ket_thuc": pr.get("ngay_ket_thuc"),
                                "du_an": pr.get("du_an"),
                                "ten_cong_viec": str(pr.get("ten_cong_viec") or "")[:180],
                                "trang_thai": pr.get("trang_thai"),
                                "tien_do_pct": pr.get("tien_do_pct"),
                            })

                    dept_kh_payload = {
                        "tong_nhan_su_co_ke_hoach": len(summary_by_staff),
                        "tong_so_dau_viec_toan_phong": len(rows_kh),
                        "tong_hop_theo_nhan_su": summary_by_staff,
                        "chi_tiet_theo_nhan_su": balanced_details,
                    }
                    traces.append({
                        "tool": "execute_readonly_sql",
                        "label": "📅 Tra cứu Kế hoạch Tuần toàn phòng (v_ke_hoach_tuan)",
                        "arguments": {"view": "v_ke_hoach_tuan", "tab_nhan_su": ""},
                        "summary": f"⚡ Kế hoạch tuần toàn phòng: {len(summary_by_staff)} nhân sự / {len(rows_kh)} đầu việc",
                    })
                    blocks.append(
                        f"[Dữ liệu Kế hoạch Công việc Tuần TOÀN PHÒNG (`v_ke_hoach_tuan` — {len(summary_by_staff)} nhân sự, {len(rows_kh)} đầu việc) — BẮT BUỘC liệt kê ĐẦY ĐỦ 100% TẤT CẢ {len(summary_by_staff)} nhân sự có trong `tong_hop_theo_nhan_su` (KHÔNG bỏ sót bất kỳ nhân sự nào!), kèm các đầu việc chính tiêu biểu của TỪNG người từ `chi_tiet_theo_nhan_su`]:\n"
                        f"{self._dump_compact(dept_kh_payload, max_list=60)}"
                    )
            except Exception:
                pass

        # 3b. Hồ sơ nhân sự Phòng Kho (`hr_nhan_su` — 24 nhân sự, đã loại bỏ CCCD & BHXH)
        # Chỉ chặn khi câu hỏi thực sự hỏi chấm công/tăng ca/vân tay/kế hoạch tuần
        is_timesheet_calc = (
            used_diem_danh
            or is_attendance_direct_q
            or is_date_staff_presence_q
            or is_weekly_plan_q
            or any(k in norm for k in ("tang ca", "lam them gio", "overtime", "bang cong", "ca dem", "ngoai troi", "handkey", "nghi phep"))
            or bool(re.search(r"\bot\b", norm))
        )
        is_staff_info_by_name = bool(matched_pk_staff) and any(
            k in norm for k in ("vi tri", "chuc vu", "chuc danh", "sinh nam", "ngay sinh", "ngay vao", "tham nien", "phong ban", "bo phan", "la ai", "lam gi", "sdt", "so dien thoai", "email", "hop dong", "thu viec", "trang thai")
        )
        has_staff_table = any(t.get("table_name") == "hr_nhan_su" for t in self.data_engine.get_catalog())
        if has_staff_table and not is_timesheet_calc and not is_doc_intent and (
            is_staff_info_by_name
            or any(
                k in norm for k in ("nhan su", "nhan vien", "quan ly kho", "phu kho", "thu kho", "xe nang", "phong kho", "bao nhieu nguoi", "may anh em", "bao nhieu anh em", "ai phu trach", "so dien thoai", "sdt", "dien thoai", "lien he", "sinh nhat", "nghi thai san", "nghi che do", "thu viec")
            )
        ):
            w_hr = ["1=1"]
            if matched_pk_staff:
                safe_st = matched_pk_staff.replace("'", "''")
                w_hr.append(f"vn_norm(ho_ten) LIKE '%{safe_st}%'")
            if any(k in norm for k in ("dang lam", "dang di lam", "hien tai", "hien co")):
                w_hr.append("vn_norm(trang_thai_cv) LIKE '%dang di lam%'")
            elif "van phong" in norm:
                w_hr.append("nhom_cham_cong = 'van_phong'")
            elif any(k in norm for k in ("truc tiep", "cong nhan", "phu kho", "xe nang")):
                w_hr.append("nhom_cham_cong = 'truc_tiep'")
            try:
                hr_res = self.data_engine.execute_readonly_sql(
                    "SELECT ma_nv, ho_ten, bo_phan, vi_tri, cap_bac, nhom_cham_cong, trang_thai_cv, gioi_tinh, ngay_sinh, ngay_bat_dau, trang_thai_tv, loai_hd, het_han_hd, email, sdt, ly_do_nghi_viec "
                    f"FROM hr_nhan_su WHERE {' AND '.join(w_hr)} ORDER BY stt LIMIT 50"
                )
                if hr_res.get("returned_rows", 0) > 0:
                    traces.append({
                        "tool": "search_staff",
                        "label": TOOL_LABELS_VN["search_staff"],
                        "arguments": {"table": "hr_nhan_su", "staff": matched_pk_staff},
                        "summary": f"⚡ Hồ sơ Nhân sự (hr_nhan_su): {hr_res.get('returned_rows', 0)} người",
                    })
                    blocks.append(f"[Hồ sơ 24 Nhân sự PHÒNG KHO (`hr_nhan_su` — không lưu CCCD/BHXH)]:\n{self._dump_compact(hr_res.get('rows', []), max_list=50)}")
            except Exception:
                pass

        # 3c. Tra cứu Cấp mới / Cấp đổi / Cấp thâm niên (Kho VTP - cột Reason for Movement: 1=Cấp mới, 2=Cấp đổi, 3=Cấp thâm niên)
        alloc_map = {
            "cap moi": "Cấp mới",
            "cap doi": "Cấp đổi",
            "cap tham nien": "Cấp thâm niên",
        }
        matched_allocs = [lbl for k_a, lbl in alloc_map.items() if k_a in norm]
        if matched_allocs or "reason for movement" in norm:
            m_dmy_a = re.search(r"\b(\d{1,2})[./-](\d{1,2})(?:[./-](202\d|\d{2}))?\b", norm)
            norm_no_date_a = re.sub(r"\b\d{1,2}[./-]\d{1,2}(?:[./-](?:202\d|\d{2}))?\b", " ", norm)
            kw_alloc = re.sub(
                r"\b(giao dich|phieu|xuat|nhap|kho|vtp|mb51|cap moi|cap doi|cap tham nien|reason for movement|vat tu|hang hoa|hang|trong|cua|cac|nhung|co|bao nhieu|luot|thong ke|danh sach|tra cuu|kiem tra|liet ke|chi tiet|tat ca|toan bo|cho|toi|minh|xem|gium|giup|tong|so luong|duoc|da|nao|gi|la|va|di|nhe|nha|thang\s*\d{1,2}|t\d{1,2}(?:[/-](?:20\d{2}|\d{2}))?|thang nay|thang truoc|tuan nay|hom nay|hom qua|ngay|nam|20\d{2})\b",
                " ",
                norm_no_date_a,
            )
            kw_alloc = re.sub(r"\s+", " ", kw_alloc).strip()
            where_a = ["kho = 'Kho VTP'", "is_main = 1"]
            if matched_allocs:
                in_vals = ", ".join(f"'{v}'" for v in matched_allocs)
                where_a.append(f"loai_cap_phat IN ({in_vals})")
            else:
                where_a.append("loai_cap_phat != ''")
            if kw_alloc:
                alloc_color_syns = {
                    "trang": ("trang", "whi", "tr-td"),
                    "cam": ("cam", "ora"),
                    "vang": ("vang", "yel"),
                    "xanh": ("xanh", "blu", "grn"),
                    "do": ("do", "red"),
                }
                for tok_a in kw_alloc.split()[:4]:
                    if tok_a in alloc_color_syns:
                        or_c = " OR ".join(f"_search_norm LIKE '%{s}%'" for s in alloc_color_syns[tok_a])
                        where_a.append(f"({or_c})")
                    else:
                        tok_safe = tok_a.replace("'", "''")
                        where_a.append(f"_search_norm LIKE '%{tok_safe}%'")
            if m_dmy_a:
                dd_a, mm_a = int(m_dmy_a.group(1)), int(m_dmy_a.group(2))
                if m_dmy_a.group(3):
                    yy_r = int(m_dmy_a.group(3))
                    yy_a = 2000 + yy_r if yy_r < 100 else yy_r
                else:
                    yy_a = dt.date.today().year
                if 1 <= mm_a <= 12 and 1 <= dd_a <= 31:
                    where_a.append(f"ngay LIKE '{yy_a:04d}-{mm_a:02d}-{dd_a:02d}%'")
            elif "hom qua" in norm:
                where_a.append(f"ngay LIKE '{(dt.date.today() - dt.timedelta(days=1)).isoformat()}%'")
            elif "hom nay" in norm:
                where_a.append(f"ngay LIKE '{dt.date.today().isoformat()}%'")
            else:
                m_mo_a = re.search(r"(?:thang\s*|(?<![a-z0-9])t)(\d{1,2})\b", norm)
                m_yr_a = re.search(r"\b(202\d)\b", norm)
                if m_mo_a and 1 <= int(m_mo_a.group(1)) <= 12:
                    mm_a = int(m_mo_a.group(1))
                    yy_a = int(m_yr_a.group(1)) if m_yr_a else dt.date.today().year
                    where_a.append(f"ngay LIKE '{yy_a:04d}-{mm_a:02d}%'")
                elif m_yr_a:
                    where_a.append(f"ngay LIKE '{int(m_yr_a.group(1)):04d}%'")
            w_sql = " AND ".join(where_a)
            sum_res = self.data_engine.execute_readonly_sql(
                f"SELECT loai_cap_phat, ma_vt, ten_vt, batch, dvt, COUNT(*) AS so_luot, ROUND(SUM(ABS(so_luong)), 2) AS tong_sl "
                f"FROM v_giao_dich WHERE {w_sql} GROUP BY loai_cap_phat, ma_vt, ten_vt, batch, dvt ORDER BY tong_sl DESC LIMIT 25"
            )
            det_res = self.data_engine.execute_readonly_sql(
                f"SELECT ngay, loai_cap_phat, ma_vt, ten_vt, batch, ABS(so_luong) AS so_luong, dvt, du_an, dien_giai "
                f"FROM v_giao_dich WHERE {w_sql} ORDER BY ngay DESC LIMIT 15"
            )
            if sum_res.get("returned_rows", 0) > 0:
                payload_a = {"tong_hop_theo_loai_va_mau": sum_res.get("rows", []), "giao_dich_gan_nhat": det_res.get("rows", [])}
                traces.append({
                    "tool": "execute_readonly_sql",
                    "label": TOOL_LABELS_VN["execute_readonly_sql"],
                    "arguments": {"loai_cap_phat": matched_allocs, "keyword": kw_alloc},
                    "summary": f"⚡ Kho VTP ({', '.join(matched_allocs) or 'Phân loại cấp phát'}): {sum_res.get('returned_rows', 0)} nhóm vật tư",
                })
                blocks.append(f"[Dữ liệu Kho VTP theo Reason for Movement (1=Cấp mới, 2=Cấp đổi, 3=Cấp thâm niên) — trình bày ĐỦ tổng số lượng từng màu/batch và vài giao dịch gần nhất]:\n{self._dump_compact(payload_a, max_list=25)}")
                return (
                    f"[DỮ LIỆU ĐÃ TRÍCH XUẤT TỨC THÌ TỪ HỆ THỐNG]\n" + "\n\n".join(blocks) + f"\n\n[CÂU HỎI CỦA NGƯỜI DÙNG]\n{message}",
                    traces,
                )

        # 4. Vật tư & Tồn kho thực tế / ZMM07 / Kệ kho / Thép tận dụng (hoặc lịch sử nhập/xuất nếu hỏi giao dịch)
        mat_code_match = re.search(r"\b((?!20[12]\d[01]\d[0-3]\d)[1-9]\d{7})\b", norm)
        # Chuẩn hóa ngày dạng DD/MM, DD.MM, DD/MM/YYYY, DD/MM/YY, "hôm nay", "hôm qua" -> YYYY-MM-DD
        m_dmy = re.search(r"\b(\d{1,2})[./-](\d{1,2})(?:[./-](20\d{2}|\d{2}))?\b", norm)
        iso_date_hint = ""
        if m_dmy:
            dd, mm = int(m_dmy.group(1)), int(m_dmy.group(2))
            if m_dmy.group(3):
                yy_r = int(m_dmy.group(3))
                yy = 2000 + yy_r if yy_r < 100 else yy_r
            else:
                yy = dt.date.today().year
            if 1 <= mm <= 12 and 1 <= dd <= 31:
                iso_date_hint = f"{yy:04d}-{mm:02d}-{dd:02d}"
        elif "hom qua" in norm:
            iso_date_hint = (dt.date.today() - dt.timedelta(days=1)).isoformat()
        elif "hom nay" in norm:
            iso_date_hint = dt.date.today().isoformat()
        elif self._extract_short_day_iso(norm):
            iso_date_hint = self._extract_short_day_iso(norm)

        if is_tx_intent and not slip_match and not is_doc_intent:
            norm_no_dmy = re.sub(r"\b\d{1,2}[./-]\d{1,2}(?:[./-](?:20\d{2}|\d{2}))?\b", " ", norm)
            kw_clean = mat_code_match.group(1) if mat_code_match else self._clean_keyword(norm_no_dmy)
            if iso_date_hint:
                # Tổng hợp CHÍNH XÁC toàn bộ nhập/xuất trong ngày trên cả 3 kho (không bị cắt dòng ở 1 kho)
                res_day = self.data_engine.summarize_by_date(iso_date_hint, keyword=kw_clean)
                n_k = len(res_day.get("theo_kho") or [])
                traces.append({
                    "tool": "summarize_by_date",
                    "label": "Tổng hợp nhập/xuất theo ngày",
                    "arguments": {"date": iso_date_hint, "keyword": kw_clean},
                    "summary": f"⚡ Ngày {iso_date_hint}: {res_day.get('tong_so_dong', 0)} dòng trên {n_k} kho",
                })
                blocks.append(f"[Tổng hợp CHÍNH XÁC Nhập / Xuất ngày {iso_date_hint} trên tất cả các kho]:\n{self._dump_compact(res_day, max_list=35)}")
            else:
                res, brief = self._execute_tool("query_slips", {"keyword": kw_clean, "limit": 12})
                traces.append({"tool": "query_slips", "label": TOOL_LABELS_VN["query_slips"], "arguments": {"keyword": kw_clean}, "summary": f"⚡ {brief}"})
                blocks.append(f"[Lịch sử giao dịch Nhập/Xuất (Kho Thép / Kho Khí Dầu VLH / Kho VTP / Z93)]:\n{self._dump_compact(res)}")
        elif not blocks:
            # 4a. Tồn kho thực tế theo Vị trí kệ (VD: "tồn thực tế tại vị trí A1-7", "vị trí B1-3")
            m_loc_inv = re.search(r"\b(?:vi tri|ke|o|khu)\s+([a-z]{1,2}\d{1,2}[-/]\d{1,2}[a-z]?)\b", norm)
            if m_loc_inv and self._has_sqlite_object("v_ton_kho"):
                loc_val = m_loc_inv.group(1).upper()
                loc_res = self.data_engine.execute_readonly_sql(
                    f"SELECT kho, sheet, loai_ton, ma_vt, ten_vt, batch, tong_ton, ton_thuc_te, dvt, so_tam_quy_doi, dvt_quy_doi, du_an, vi_tri "
                    f"FROM v_ton_kho WHERE UPPER(vi_tri) LIKE '%{loc_val}%' ORDER BY tong_ton DESC LIMIT 50"
                )
                traces.append({
                    "tool": "execute_readonly_sql",
                    "label": f"📍 Tra cứu Tồn kho theo Vị trí ({loc_val} — v_ton_kho)",
                    "arguments": {"view": "v_ton_kho", "vi_tri": loc_val},
                    "summary": f"⚡ Vị trí {loc_val}: {loc_res.get('returned_rows', 0)} dòng tồn",
                })
                blocks.append(f"[Dữ liệu Tồn kho tại Vị trí `{loc_val}` (`v_ton_kho`)]:\n{self._dump_compact(loc_res.get('rows', []), max_list=50)}")

            # 4b. Kế hoạch giao hàng (View v_ke_hoach_giao_hang — Kho Thép / Sơn / VLH)
            if not blocks and any(k in norm for k in ("ke hoach giao hang", "lich giao hang")) and self._has_sqlite_object("v_ke_hoach_giao_hang"):
                w_khgh = ["1=1"]
                m_mo_gh = re.search(r"(?:thang\s*|(?<![a-z0-9])t)(\d{1,2})\b", norm)
                if m_mo_gh and 1 <= int(m_mo_gh.group(1)) <= 12:
                    w_khgh.append(f"ngay_du_kien LIKE '%-{int(m_mo_gh.group(1)):02d}-%'")
                if any(k in norm for k in ("son", "vlh", "cam ly", "khi")):
                    w_khgh.append("vn_norm(kho) LIKE '%khi%' OR vn_norm(ten_vt) LIKE '%son%' OR vn_norm(kho) LIKE '%vlh%'")
                khgh_res = self.data_engine.execute_readonly_sql(
                    f"SELECT kho, ngay_du_kien, so_ib, ncc, ma_vt, ten_vt, so_luong, sl_con_lai, dvt, batch, du_an, so_po, trang_thai, ghi_chu "
                    f"FROM v_ke_hoach_giao_hang WHERE {' AND '.join(f'({w})' for w in w_khgh)} ORDER BY ngay_du_kien DESC LIMIT 45"
                )
                if khgh_res.get("returned_rows", 0) == 0 and len(w_khgh) > 1:
                    khgh_res = self.data_engine.execute_readonly_sql(
                        "SELECT kho, ngay_du_kien, so_ib, ncc, ma_vt, ten_vt, so_luong, sl_con_lai, dvt, batch, du_an, so_po, trang_thai, ghi_chu "
                        "FROM v_ke_hoach_giao_hang ORDER BY ngay_du_kien DESC LIMIT 45"
                    )
                traces.append({
                    "tool": "execute_readonly_sql",
                    "label": "🚚 Tra cứu Kế hoạch Giao hàng (v_ke_hoach_giao_hang)",
                    "arguments": {"view": "v_ke_hoach_giao_hang"},
                    "summary": f"⚡ Kế hoạch giao hàng: {khgh_res.get('returned_rows', 0)} dòng",
                })
                blocks.append(f"[Dữ liệu Kế hoạch Giao hàng (`v_ke_hoach_giao_hang`)]:\n{self._dump_compact(khgh_res.get('rows', []), max_list=45)}")

            # 4c. Thép tận dụng (gs_tandung_thep_tan_dung)
            if not blocks and "thep tan dung" in norm and self._has_sqlite_object("gs_tandung_thep_tan_dung"):
                td_cnt = self.data_engine.execute_readonly_sql("SELECT COUNT(*) AS tong_dong FROM gs_tandung_thep_tan_dung")
                td_rows = self.data_engine.execute_readonly_sql("SELECT * FROM gs_tandung_thep_tan_dung LIMIT 40")
                n_td = int(((td_cnt.get("rows") or [{}])[0]).get("tong_dong") or 0)
                traces.append({
                    "tool": "execute_readonly_sql",
                    "label": "♻️ Tra cứu Kho Thép Tận Dụng (gs_tandung_thep_tan_dung)",
                    "arguments": {"table": "gs_tandung_thep_tan_dung"},
                    "summary": f"⚡ Thép tận dụng: {n_td:,} dòng",
                })
                blocks.append(f"[Dữ liệu Kho Thép Tận Dụng (`gs_tandung_thep_tan_dung` — tổng {n_td:,} dòng)]:\n{self._dump_compact(td_rows.get('rows', []), max_list=40)}")

            # 4d. Sơn / VLH sắp hết hạn (FEFO — ưu tiên xuất trước, v_ton_kho Kho Khí Dầu VLH)
            if not blocks and any(k in norm for k in ("sap het han", "het han", "han su dung", "fefo")) and any(k in norm for k in ("son", "jotun", "thinner", "lo ", "vlh", "hoa chat")) and self._has_sqlite_object("v_ton_kho"):
                w_fefo = ["kho = 'Kho Khí Dầu VLH'", "tong_ton > 0"]
                if "jotun" in norm:
                    w_fefo.append("vn_norm(ten_vt) LIKE '%jotun%'")
                fefo_res = self.data_engine.execute_readonly_sql(
                    f"SELECT ma_vt, ten_vt, batch, tong_ton, ton_kha_dung, ton_blocked, dvt, du_an, vi_tri "
                    f"FROM v_ton_kho WHERE {' AND '.join(w_fefo)} ORDER BY batch ASC, tong_ton DESC LIMIT 45"
                )
                traces.append({
                    "tool": "execute_readonly_sql",
                    "label": "🎨 Kiểm tra Tồn Sơn/VLH theo lô & FEFO (v_ton_kho)",
                    "arguments": {"view": "v_ton_kho", "kho": "Kho Khí Dầu VLH"},
                    "summary": f"⚡ Tồn Sơn/VLH FEFO: {fefo_res.get('returned_rows', 0)} lô đang tồn",
                })
                blocks.append(f"[Danh sách các lô Sơn/VLH đang tồn trong `Kho Khí Dầu VLH` (`v_ton_kho` — kiểm tra batch/hạn sử dụng để ưu tiên xuất FEFO)]:\n{self._dump_compact(fefo_res.get('rows', []), max_list=45)}")

            only_low = any(k in norm for k in ("block", "bi khoa", "sap het", "nhap gap", "canh bao", "ton thap"))
            kw_mat = mat_code_match.group(1) if mat_code_match else self._clean_keyword(norm)
            is_chitchat = norm.strip() in ("chao", "xin chao", "hi", "hello", "alo", "cam on", "thanks", "ok", "oke", "ban la ai")
            # Nếu hỏi tồn kho tổng quát (vd "kiểm tra tồn kho thép hiện tại", "tồn kho sơn", "tồn kho hiện tại") -> dùng summarize_inventory tổng hợp TOÀN BỘ bảng thay vì chỉ lấy 25 dòng đầu!
            broad_inv_words = {"", "thep", "thep tam", "thep hinh", "thep ong", "son", "khi", "day han", "bao ho", "phu tung", "hoa chat"}
            is_bare_number_or_date = bool(
                kw_mat and (
                    re.fullmatch(r"\d{1,4}", kw_mat)
                    or re.fullmatch(r"(?:ngay\s*)?\d{1,2}(?:[./-]\d{1,2}(?:[./-]\d{2,4})?)?", kw_mat)
                )
            )
            is_export_not_inv = bool(
                is_pkl_early
                or _is_multi_domain_proj_export
                or (
                    any(k in norm for k in ("xuat hang", "xuat duoc", "da xuat", "xuat cho", "xuat kho", "xuat ra", "xuat bao nhieu"))
                    and "ton" not in norm.replace("tong", "")
                )
            )
            if not blocks and not is_chitchat and not is_export_not_inv and not only_low and not mat_code_match and "ton" in norm and kw_mat in broad_inv_words:
                res_inv, brief_inv = self._execute_tool("summarize_inventory", {"keyword": kw_mat})
                if res_inv.get("tong_theo_kho_va_loai"):
                    traces.append({"tool": "summarize_inventory", "label": TOOL_LABELS_VN["summarize_inventory"], "arguments": {"keyword": kw_mat}, "summary": f"⚡ {brief_inv}"})
                    blocks.append(f"[Tổng hợp CHÍNH XÁC toàn bộ tồn kho (SAP ZMM07 khả dụng UU + Blocked + Tồn thực tế theo vị trí)]:\n{self._dump_compact(res_inv, max_list=15)}")
            elif not blocks and not is_chitchat and not is_export_not_inv and (only_low or (kw_mat and not is_bare_number_or_date and kw_mat not in ("may", "cong", "tru", "nhan", "chia", "so", "tinh", "la", "gi") and len(kw_mat.split()) <= 5)):
                res, brief = self._execute_tool("search_materials", {"keyword": "" if only_low and not kw_mat else kw_mat, "only_low_stock": only_low, "limit": 35})
                if res.get("matched_count", 0) > 0:
                    traces.append({"tool": "search_materials", "label": TOOL_LABELS_VN["search_materials"], "arguments": {"keyword": kw_mat, "only_low_stock": only_low}, "summary": f"⚡ {brief}"})
                    blocks.append(f"[Dữ liệu Tồn kho ZMM07 / Tồn thực tế / Kệ kho / Thép tận dụng]:\n{self._dump_compact(res, max_list=35)}")
            elif not blocks and not is_chitchat and not is_export_not_inv and any(k in norm for k in ("trong kho", "con du khong", "con khong", "can gap")):
                # Fallback tình huống (VD: "cần gấp 5 tấm thép 60mm trong kho còn đủ không?") -> rút gọn về tên vật tư + kích thước
                m_dim = re.search(r"\b(thep\s*(?:tam|hinh|ong)?\s*\d{1,3}\s*mm|\d{1,3}\s*mm|son\s+[a-z0-9]+|day\s+han)\b", norm)
                kw_sit = re.sub(r"\s+", " ", m_dim.group(1)).strip() if m_dim else " ".join(kw_mat.split()[:3])
                if kw_sit:
                    res, brief = self._execute_tool("search_materials", {"keyword": kw_sit, "only_low_stock": False, "limit": 35})
                    if res.get("matched_count", 0) > 0:
                        traces.append({"tool": "search_materials", "label": TOOL_LABELS_VN["search_materials"], "arguments": {"keyword": kw_sit}, "summary": f"⚡ {brief}"})
                        blocks.append(f"[Dữ liệu Tồn kho ZMM07 / Tồn thực tế / Kệ kho]:\n{self._dump_compact(res, max_list=35)}")

        # 5. Tổng quan kho chung
        if not blocks and any(k in norm for k in ("tong quan", "tinh hinh kho", "bao cao nhanh", "hom nay co gi", "5 sheet", "google sheet")):
            res, brief = self._execute_tool("get_warehouse_overview", {})
            traces.append({"tool": "get_warehouse_overview", "label": TOOL_LABELS_VN["get_warehouse_overview"], "arguments": {}, "summary": f"⚡ {brief}"})
            blocks.append(f"[Tổng quan chỉ số KPI Kho & 5 Google Sheets]:\n{self._dump_compact(res)}")

        if not blocks:
            return "", []
        joined = "\n\n".join(blocks)
        return f"[DỮ LIỆU ĐÃ TRÍCH XUẤT TỨC THÌ TỪ HỆ THỐNG]\n{joined}\n\n[CÂU HỎI CỦA NGƯỜI DÙNG]\n{message}", traces

    _WORKSPACE_CONTEXT_CUES = (
        "dang mo",
        "dang chon",
        "dang boi den",
        "dang xem",
        "dang lam viec",
        "o nay",
        "vung nay",
        "bang nay",
        "sheet nay",
        "file nay",
        "tai lieu nay",
        "cot nay",
        "dong nay",
        "hang nay",
        "man hinh",
        "trong excel",
        "tren excel",
        "tren sheet",
        "cua so dang mo",
        "so lieu nay",
        "du lieu nay",
        "ma nay",
        "cac ma nay",
        "cac dong nay",
        "kiem tra giup",
        "check giup",
        "doi chieu voi kho",
    )

    _WS_APP_LABELS = {
        "excel": "Microsoft Excel",
        "google_sheets": "Google Sheets",
        "sap_gui": "SAP GUI",
        "word": "Microsoft Word",
        "pdf": "Tài liệu PDF",
        "browser": "Trình duyệt",
        "other": "Ứng dụng đang mở",
    }

    @classmethod
    def _is_workspace_context_query(cls, norm: str) -> bool:
        """Phát hiện câu hỏi đang nhắc tới file/sheet/vùng ô đang mở hoặc đang chọn trên màn hình."""
        return any(cue in norm for cue in cls._WORKSPACE_CONTEXT_CUES)

    @classmethod
    def _format_workspace_context_block(
        cls,
        workspace_context: dict[str, Any] | None,
        compact: bool = False,
    ) -> str:
        """Định dạng khối [NGỮ CẢNH PHIÊN LÀM VIỆC HIỆN TẠI] gọn, giàu tín hiệu cho LLM."""
        if not workspace_context or not workspace_context.get("available"):
            return ""
        app_type = str(workspace_context.get("app_type") or "other").strip().lower()
        app_label = cls._WS_APP_LABELS.get(app_type, app_type.upper() or "Ứng dụng")
        display_label = str(
            workspace_context.get("display_label")
            or workspace_context.get("window_title")
            or ""
        ).strip()
        matched_sheet_label = str(workspace_context.get("matched_sheet_label") or "").strip()

        raw_tables = workspace_context.get("matched_tables") or []
        tables_fmt: list[str] = []
        for item in raw_tables[:6]:
            if isinstance(item, dict):
                tn = str(item.get("table_name") or item.get("name") or "").strip()
                if tn:
                    tables_fmt.append(tn)
            elif item:
                tables_fmt.append(str(item).strip())

        raw_docs = workspace_context.get("matched_docs") or []
        docs_fmt: list[str] = []
        for item in raw_docs[:4]:
            if isinstance(item, dict):
                dn = str(item.get("filename") or item.get("title") or "").strip()
                if dn:
                    docs_fmt.append(dn)
            elif item:
                docs_fmt.append(str(item).strip())

        excel_info = workspace_context.get("excel") if isinstance(workspace_context.get("excel"), dict) else None
        sel_md = ""
        excel_line = ""
        if excel_info:
            wb = str(excel_info.get("workbook") or "").strip()
            sh = str(excel_info.get("sheet") or "").strip()
            addr = str(excel_info.get("address") or "").strip()
            parts_ex = [p for p in (wb, f"Sheet `{sh}`" if sh else "", f"Vùng chọn `{addr}`" if addr else "") if p]
            if parts_ex:
                excel_line = " | ".join(parts_ex)
            sel_md = str(excel_info.get("selection_markdown") or "").strip()

        if compact:
            hint_parts = [f"Ứng dụng: {app_label}"]
            if display_label:
                hint_parts.append(f"Tệp/Cửa sổ: {display_label}")
            if matched_sheet_label:
                hint_parts.append(f"Google Sheet khớp: {matched_sheet_label}")
            if tables_fmt:
                hint_parts.append(f"Bảng SQLite liên quan: {', '.join(tables_fmt[:4])}")
            if docs_fmt:
                hint_parts.append(f"Tài liệu khớp: {', '.join(docs_fmt[:2])}")
            lines = [
                "[NGỮ CẢNH PHIÊN LÀM VIỆC HIỆN TẠI (chỉ dùng nếu câu hỏi liên quan trực tiếp)]",
                "- " + " | ".join(hint_parts),
            ]
            if excel_line:
                lines.append(f"- Excel: {excel_line}")
            if sel_md:
                trimmed = sel_md[:600] + ("…" if len(sel_md) > 600 else "")
                lines.append(f"- Ô đang chọn:\n{trimmed}")
            return "\n".join(lines)

        lines = ["[NGỮ CẢNH PHIÊN LÀM VIỆC HIỆN TẠI]"]
        lines.append(f"- Ứng dụng đang làm việc: **{app_label}**")
        if display_label:
            lines.append(f"- Tệp / Cửa sổ: {display_label}")
        if matched_sheet_label:
            lines.append(f"- Google Sheet khớp trong hệ thống: {matched_sheet_label}")
        if tables_fmt:
            lines.append(f"- Bảng SQLite tương ứng (ưu tiên truy vấn khi cần): {', '.join(f'`{t}`' for t in tables_fmt)}")
        if docs_fmt:
            lines.append(f"- Tài liệu SOP/PDF/Word tương ứng: {', '.join(f'`{d}`' for d in docs_fmt)}")
        if excel_line:
            lines.append(f"- Chi tiết Excel đang mở: {excel_line}")
        if sel_md:
            trimmed = sel_md[:2800] + ("\n… (đã rút gọn vùng chọn)" if len(sel_md) > 2800 else "")
            lines.append(f"- Dữ liệu vùng ô đang chọn trong Excel:\n{trimmed}")
        elif workspace_context.get("summary_text"):
            lines.append(f"- Tóm tắt ngữ cảnh: {str(workspace_context['summary_text'])[:400]}")
        return "\n".join(lines)

    def _resolve_active_skill(
        self,
        message: str,
        skill_slug: str | None = None,
    ) -> tuple[dict[str, Any] | None, str]:
        """Nhận diện và nạp Skill Plugin từ `skill_slug` hoặc lệnh slash ở đầu câu (VD: `/baocao`, `/email`, `/abc`, `/sap`, `/chamcong`, `/excel`)."""
        if not self.skill_registry:
            return None, message
        m = re.match(r"^\s*(/[a-zA-Z0-9_-]+)(?:\s+(.*))?$", message or "", flags=re.DOTALL)
        detected_slash = m.group(1).lower() if m else ""
        remainder = (m.group(2) or "").strip() if m else ""

        skill: dict[str, Any] | None = None
        if skill_slug:
            try:
                skill = self.skill_registry.get_skill(skill_slug)
            except Exception:
                skill = None
        if skill is None and detected_slash:
            try:
                skill = self.skill_registry.get_skill(detected_slash)
            except Exception:
                skill = None

        if not skill:
            return None, message

        if detected_slash:
            clean_msg = remainder or f"Thực hiện kỹ năng {skill.get('name', detected_slash)} dựa trên dữ liệu kho mới nhất."
            return skill, clean_msg
        return skill, message

    def chat(
        self,
        message: str,
        session_id: str = "default",
        model_override: str | None = None,
        workspace_context: dict[str, Any] | None = None,
        skill_slug: str | None = None,
    ) -> dict[str, Any]:
        """Thực thi chat đồng bộ (gom kết quả từ luồng chat_stream siêu tốc)."""
        full_text = ""
        traces: list[dict[str, Any]] = []
        done_meta: dict[str, Any] = {}

        for evt in self.chat_stream(
            message=message,
            session_id=session_id,
            model_override=model_override,
            workspace_context=workspace_context,
            skill_slug=skill_slug,
        ):
            etype = evt.get("type")
            if etype == "trace":
                traces.append(evt["trace"])
            elif etype == "delta":
                full_text += evt.get("text", "")
            elif etype == "replace":
                full_text = evt.get("text", "")
            elif etype == "done":
                done_meta = evt

        return {
            "reply": full_text.strip(),
            "interaction_id": done_meta.get("interaction_id"),
            "mode": done_meta.get("mode", "gemini"),
            "model": done_meta.get("model", ""),
            "elapsed_sec": done_meta.get("elapsed_sec", 0.0),
            "tool_traces": traces,
            "suggested_followups": done_meta.get("suggested_followups", []),
        }

    def _chat_stream_legacy_interactions(
        self,
        message: str,
        session_id: str = "default",
        model_override: str | None = None,
    ) -> Generator[dict[str, Any], None, None]:
        """[CŨ — giữ lại để tham chiếu] Luồng qua Interactions API (đo thực tế chậm hơn 3–5 giây so với generate_content)."""
        t_start = time.perf_counter()
        settings = get_settings()
        api_key = settings["api_key"]
        model = model_override if (model_override and model_override in VALID_MODEL_IDS) else settings["model"]

        if not api_key:
            fb = self._offline_fallback_response(message, session_id=session_id)
            for tr in fb["tool_traces"]:
                yield {"type": "trace", "trace": tr}
            yield {"type": "replace", "text": fb["reply"]}
            yield {
                "type": "done",
                "interaction_id": None,
                "mode": "offline_fallback",
                "model": "local-sqlite-search",
                "elapsed_sec": round(time.perf_counter() - t_start, 2),
                "suggested_followups": fb["suggested_followups"],
            }
            return

        client = self._get_client(api_key)
        # Trích xuất trước từ SQLite trong ~3ms để cắt bỏ hoàn toàn sơ đồ 12 công cụ & vòng gọi hàm mạng khi câu hỏi thuộc nghiệp vụ phổ biến
        enriched_input, prefetched_traces = self._fast_prefetch_context(message)
        is_fast_direct = bool(prefetched_traces)
        effective_user_input = enriched_input if is_fast_direct else message
        system_instruction = self._build_fast_direct_instruction() if is_fast_direct else self._build_system_instruction()
        active_tools = None if is_fast_direct else WAREHOUSE_TOOLS
        prev_id = self.session_interactions.get(session_id)

        candidate_models = [model]
        for fb_m in ("gemini-3.5-flash-lite", "gemini-3.1-flash-lite", "gemini-4-argon", "gemini-4-hydrogen"):
            if fb_m not in candidate_models:
                candidate_models.append(fb_m)

        last_exc: Exception | None = None
        for idx, active_model in enumerate(candidate_models):
            all_traces: list[dict[str, Any]] = []
            gen_cfg = self._get_fast_generation_config(active_model)
            use_prev = prev_id if idx == 0 else None

            try:
                for tr in prefetched_traces:
                    all_traces.append(tr)
                    yield {"type": "trace", "trace": tr}

                stream = self._create_stream_with_recovery(
                    client=client,
                    model=active_model,
                    user_input=effective_user_input,
                    raw_message=message,
                    system_instruction=system_instruction,
                    gen_cfg=gen_cfg,
                    tools=active_tools,
                    prev_id=use_prev,
                    session_id=session_id,
                )

                accumulated_text = ""
                current_interaction_id: str | None = None
                rounds = 0
                max_rounds = 6

                while True:
                    pending_calls: list[dict[str, Any]] = []
                    active_call: dict[str, Any] | None = None

                    for event in stream:
                        ev_type = getattr(event, "event_type", "")
                        if ev_type == "interaction.created":
                            current_interaction_id = event.interaction.id
                        elif ev_type == "step.start":
                            step = event.step
                            if getattr(step, "type", "") == "function_call":
                                init_args = getattr(step, "arguments", None)
                                active_call = {
                                    "id": step.id,
                                    "name": step.name,
                                    "args_dict": dict(init_args) if isinstance(init_args, dict) and init_args else None,
                                    "args_json": "",
                                }
                                pending_calls.append(active_call)
                            else:
                                active_call = None
                        elif ev_type == "step.delta":
                            delta = event.delta
                            dtype = getattr(delta, "type", "")
                            if dtype == "text" and getattr(delta, "text", ""):
                                chunk = delta.text
                                accumulated_text += chunk
                                yield {"type": "delta", "text": chunk}
                            elif dtype == "arguments_delta" and active_call is not None:
                                active_call["args_json"] += getattr(delta, "arguments", "") or ""
                        elif ev_type == "interaction.completed":
                            if getattr(event, "interaction", None) and getattr(event.interaction, "id", None):
                                current_interaction_id = event.interaction.id

                    if not pending_calls or rounds >= max_rounds:
                        break

                    rounds += 1
                    function_results_input: list[dict[str, Any]] = []
                    for fc in pending_calls:
                        fn_name = fc["name"]
                        fn_args: dict[str, Any] = fc["args_dict"] or {}
                        if not fn_args and fc["args_json"].strip():
                            try:
                                fn_args = json.loads(fc["args_json"])
                            except Exception:
                                fn_args = {}

                        tool_output, brief = self._execute_tool(fn_name, fn_args)
                        tr_obj = {
                            "tool": fn_name,
                            "label": TOOL_LABELS_VN.get(fn_name, fn_name),
                            "arguments": fn_args,
                            "summary": brief,
                        }
                        all_traces.append(tr_obj)
                        yield {"type": "trace", "trace": tr_obj}

                        function_results_input.append(
                            {
                                "type": "function_result",
                                "name": fn_name,
                                "call_id": fc["id"],
                                "result": [
                                    {
                                        "type": "text",
                                        "text": json.dumps(tool_output, ensure_ascii=False, default=str),
                                    }
                                ],
                            }
                        )

                    stream = client.interactions.create(
                        model=active_model,
                        previous_interaction_id=current_interaction_id,
                        system_instruction=system_instruction,
                        generation_config=gen_cfg,
                        tools=WAREHOUSE_TOOLS,
                        input=function_results_input,
                        stream=True,
                    )

                if not accumulated_text.strip():
                    msg_empty = "Tôi đã kiểm tra dữ liệu kho nhưng chưa tạo được nội dung tóm tắt. Bạn vui lòng hỏi cụ thể hơn nhé."
                    accumulated_text = msg_empty
                    yield {"type": "delta", "text": msg_empty}

                if current_interaction_id:
                    self.session_interactions[session_id] = current_interaction_id
                hist = self.session_history_text.setdefault(session_id, [])
                hist.append({"role": "user", "text": message})
                hist.append({"role": "assistant", "text": accumulated_text[:800]})
                if len(hist) > 10:
                    self.session_history_text[session_id] = hist[-10:]

                yield {
                    "type": "done",
                    "interaction_id": current_interaction_id,
                    "mode": "gemini",
                    "model": active_model,
                    "elapsed_sec": round(time.perf_counter() - t_start, 2),
                    "suggested_followups": self._suggest_followups(message, all_traces),
                }
                return

            except Exception as exc:
                last_exc = exc
                err_lower = str(exc).lower()
                if any(tok in err_lower for tok in ("503", "429", "high demand", "unavailable", "timeout", "overloaded")):
                    continue
                break

        err_msg = str(last_exc) if last_exc else "Unknown Gemini error"
        fb = self._offline_fallback_response(message, session_id=session_id, api_error=err_msg)
        for tr in fb["tool_traces"]:
            yield {"type": "trace", "trace": tr}
        yield {"type": "replace", "text": fb["reply"]}
        yield {
            "type": "done",
            "interaction_id": None,
            "mode": "offline_fallback",
            "model": "local-sqlite-search",
            "elapsed_sec": round(time.perf_counter() - t_start, 2),
            "suggested_followups": fb["suggested_followups"],
        }

    # -------------------- LUỒNG TRẢ LỜI SIÊU TỐC (generate_content streaming) --------------------

    def _build_source_attribution_footer(
        self,
        traces: list[dict[str, Any]],
        collected_results: list[tuple[str, dict[str, Any]]] | None = None,
    ) -> str:
        """Tạo chân trang `📌 Nguồn dữ liệu:` 100% deterministic từ các công cụ/bảng/tài liệu thực sự đã truy vấn trong lượt đó."""
        if not traces:
            return ""
        sources: list[str] = []

        def _add(src: str) -> None:
            s = (src or "").strip()
            if s and s not in sources:
                sources.append(s)

        collected = collected_results or []
        catalog_map: dict[str, str] | None = None

        def _friendly_table_name(tn: str) -> str:
            nonlocal catalog_map
            if catalog_map is None:
                catalog_map = {}
                try:
                    for t in self.data_engine.get_catalog():
                        raw_tn = str(t.get("table_name") or "").lower()
                        sf = str(t.get("source_file") or "").strip()
                        sh = str(t.get("sheet_name") or "").strip()
                        sf_clean = re.sub(r"^(?:Google Sheets|LAN Share)\s*:\s*", "", sf, flags=re.IGNORECASE).strip()
                        label = sf_clean or sh
                        if sh and sh.lower() not in label.lower():
                            label = f"{label} ({sh})"
                        if raw_tn and label:
                            catalog_map[raw_tn] = label
                except Exception:
                    pass
            return catalog_map.get(tn.lower(), "")

        sop_files: list[str] = []
        mat_khos: list[str] = []
        fuzzy_sheets: list[str] = []
        for cname, cdata in collected:
            if not isinstance(cdata, dict):
                continue
            if cname == "search_sop_documents":
                for r in (cdata.get("results") or [])[:5]:
                    fn = str(r.get("filename") or "").strip()
                    if fn and fn not in sop_files:
                        sop_files.append(fn)
            elif cname in ("search_materials", "summarize_inventory"):
                for item in (cdata.get("items") or cdata.get("tong_theo_kho_va_loai") or [])[:20]:
                    if isinstance(item, dict):
                        k = str(item.get("kho") or "").strip()
                        if k and k not in mat_khos:
                            mat_khos.append(k)
            elif cname == "fuzzy_search_all_sheets":
                for m in (cdata.get("matches_by_sheet") or [])[:5]:
                    sf = str(m.get("source_file") or m.get("sheet_name") or "").strip()
                    if sf and sf not in fuzzy_sheets:
                        fuzzy_sheets.append(sf)

        for tr in traces:
            tname = str(tr.get("tool") or "").strip()
            args = tr.get("arguments") or {}
            if tname in ("skill_plugin", "workspace_context", "remember_warehouse_knowledge"):
                continue

            if tname == "search_sop_documents":
                if sop_files:
                    _add("Tài liệu SOP/PDF/Word: " + ", ".join(sop_files[:4]))
                else:
                    _add("Kho tài liệu Quy trình SOP / PDF / Word")
            elif tname in ("search_materials", "summarize_inventory"):
                if mat_khos:
                    _add("Google Sheet " + " / ".join(mat_khos[:3]) + " (ZMM07 & Tồn kho)")
                else:
                    _add("Google Sheet Kho Thép / Kho Khí Dầu VLH / Kho VTP (ZMM07 & Tồn kho)")
            elif tname in ("summarize_by_date", "summarize_by_period", "summarize_transactions", "query_slips", "get_slip_details"):
                _add("Google Sheet Kho Thép / Kho VTP (tab MB51) / Kho Khí Dầu VLH")
            elif tname == "get_material_timeline":
                _add("Truy xuất nguồn gốc Lô hàng (ZMM07 Tồn kho & MB51 Lịch sử giao dịch)")
            elif tname == "query_gas_debt":
                _add("Google Sheet THEO DÕI CÔNG NỢ KHÍ")
            elif tname == "query_overtime":
                _add("Google Sheet Bản sao của TĂNG CA KHO (tab Nhập liệu) & BẢNG CÔNG TRỰC TIẾP (tab VAN TAY)")
            elif tname == "search_staff":
                _add("Quản Lý Nhân Sự.xlsm (tab Danh Sách NV)")
            elif tname == "search_images_and_pdfs":
                _add("Google Sheet Hình ảnh - PDF (Google Drive)")
            elif tname == "get_warehouse_overview":
                _add("Tổng hợp Google Sheets Kho (Kho Thép, Kho Khí Dầu VLH, Kho VTP, Công nợ Vỏ Khí) & Quản Lý Nhân Sự.xlsm")
            elif tname == "fuzzy_search_all_sheets":
                if fuzzy_sheets:
                    _add(", ".join(fuzzy_sheets[:3]))
                else:
                    _add("Hệ thống Google Sheets & Excel Kho")
            elif tname in ("run_sap_warehouse_query", "inspect_sap_tcode_screen"):
                tc = str(args.get("tcode") or "").upper()
                _add(f"Phần mềm SAP GUI{f' (T-Code {tc})' if tc else ''}")
            elif tname == "execute_readonly_sql":
                blob = " ".join([
                    str(args.get("view") or ""),
                    str(args.get("table") or ""),
                    str(args.get("sql_query") or ""),
                    str(tr.get("label") or ""),
                ]).lower()
                matched_any_sql_src = False
                sql_map = (
                    (("v_xuat_hang_tp", "xuat_hang_tp"), "Google Sheet Báo cáo Xuất Hàng Thành Phẩm (tab Trang tính1)"),
                    (("v_no_phieu_thep", "gs_thep_tiendo_db"), "Google Sheet Kho Thép (tab Thép & TienDo_DB)"),
                    (("v_theo_doi_pr", "pr_theo_doi"), "Google Sheet Kho VTP (tab theo dõi PR)"),
                    (("v_diem_danh", "hr_diem_danh"), "Google Sheet Báo cáo đi làm hằng ngày (tab ChamCong)"),
                    (("v_cham_cong_van_tay", "hr_cham_cong"), "BẢNG CÔNG TRỰC TIẾP (tab VAN TAY) & Quản Lý Nhân Sự.xlsm (tab Danh Sách NV)"),
                    (("v_tang_ca", "hr_tang_ca_dk"), "Google Sheet Bản sao của TĂNG CA KHO (tab Nhập liệu) & BẢNG CÔNG TRỰC TIẾP (tab VAN TAY)"),
                    (("v_ke_hoach_tuan", "kh_ke_hoach_tuan", "kh_du_an"), "Báo cáo Kế hoạch Tuần - Bộ phận Kho vận (theo tab cá nhân)"),
                    (("hr_nhan_su",), "Quản Lý Nhân Sự.xlsm (tab Danh Sách NV)"),
                    (("v_ton_kho",), "Google Sheet Kho Thép / Kho Khí Dầu VLH / Kho VTP (ZMM07 & Tồn kho)"),
                    (("v_giao_dich", "loai_cap_phat"), "Google Sheet Kho Thép / Kho VTP (tab MB51) / Kho Khí Dầu VLH"),
                    (("v_cong_no_vo_khi",), "Google Sheet THEO DÕI CÔNG NỢ KHÍ"),
                    (("v_ke_hoach_giao_hang",), "Google Sheet Kho Thép (tab Kế hoạch giao hàng)"),
                )
                for keys, label in sql_map:
                    if any(k in blob for k in keys):
                        _add(label)
                        matched_any_sql_src = True
                if not matched_any_sql_src:
                    for m_tbl in re.findall(r"\b(?:gs|lan|hr|kh|sap)_[a-z0-9_]+\b", blob):
                        friendly = _friendly_table_name(m_tbl)
                        if friendly:
                            _add(friendly)
                            matched_any_sql_src = True
                if not matched_any_sql_src:
                    _add("Cơ sở dữ liệu Kho (Google Sheets & Excel nội bộ)")

        if not sources:
            return ""
        return "\n\n---\n📌 **Nguồn dữ liệu:** " + " ; ".join(sources[:4])

    @staticmethod
    def _strip_source_footer(text: str) -> str:
        """Loại bỏ dòng chân trang `📌 **Nguồn dữ liệu:**` và đường kẻ `---` ở cuối tin nhắn lịch sử."""
        if not text:
            return ""
        cleaned = re.sub(r"\n*---\s*\n*📌\s*\*\*Nguồn dữ liệu:\*\*.*$", "", text, flags=re.DOTALL)
        cleaned = re.sub(r"\n*📌\s*\*\*Nguồn dữ liệu:\*\*.*$", "", cleaned, flags=re.DOTALL)
        return cleaned.strip()

    @classmethod
    def _compact_history_reply(cls, text: str, max_chars: int = 420) -> str:
        """Nén câu trả lời cũ của model trong lịch sử hội thoại để tránh loãng ngữ cảnh ở cuộc thoại dài."""
        s = cls._strip_source_footer(text)
        if not s:
            return ""
        # Rút gọn khối biểu đồ chart-json cũ (nếu có)
        s = re.sub(r"```chart-json\s*[\s\S]*?```", "[đã vẽ biểu đồ]", s)

        # Nén các bảng Markdown dài: giữ header + separator + tối đa 2 dòng đầu (+ dòng Tổng nếu có)
        lines = s.splitlines()
        out_lines: list[str] = []
        i = 0
        n = len(lines)
        while i < n:
            ln = lines[i]
            if ln.strip().startswith("|") and i + 1 < n and re.match(r"^\s*\|[\s:\-|]+\|\s*$", lines[i + 1]):
                tbl_header = lines[i]
                tbl_sep = lines[i + 1]
                j = i + 2
                data_rows: list[str] = []
                while j < n and lines[j].strip().startswith("|"):
                    data_rows.append(lines[j])
                    j += 1
                out_lines.append(tbl_header)
                out_lines.append(tbl_sep)
                if len(data_rows) <= 2:
                    out_lines.extend(data_rows)
                else:
                    out_lines.extend(data_rows[:2])
                    # Giữ thêm dòng Tổng cộng ở cuối bảng nếu có
                    extra_rows = data_rows[2:]
                    summary_rows = [
                        r for r in extra_rows
                        if re.search(r"\b(tong|tổng|total)\b", r, flags=re.IGNORECASE)
                    ]
                    if summary_rows:
                        out_lines.append(summary_rows[-1])
                        omitted = len(extra_rows) - 1
                    else:
                        omitted = len(extra_rows)
                    if omitted > 0:
                        out_lines.append(f"[... đã rút gọn {omitted} dòng bảng cũ]")
                i = j
            else:
                if ln.strip() == "---":
                    i += 1
                    continue
                out_lines.append(ln)
                i += 1

        compacted = re.sub(r"\n{3,}", "\n\n", "\n".join(out_lines)).strip()
        if len(compacted) <= max_chars:
            return compacted
        # Cắt sạch ở ranh giới dòng hoặc khoảng trắng
        cut = compacted[:max_chars]
        nl_pos = cut.rfind("\n")
        if nl_pos >= int(max_chars * 0.55):
            cut = cut[:nl_pos]
        else:
            sp_pos = cut.rfind(" ")
            if sp_pos >= int(max_chars * 0.7):
                cut = cut[:sp_pos]
        return cut.rstrip(" ,;:-") + "…"

    def _history_contents(self, session_id: str) -> list[types.Content]:
        hist = self.session_history_text.get(session_id, [])[-8:]
        if not hist:
            return []
        last_model_idx = -1
        for idx, m in enumerate(hist):
            if m.get("role") != "user":
                last_model_idx = idx

        contents: list[types.Content] = []
        for idx, m in enumerate(hist):
            raw_text = str(m.get("text") or "").strip()
            if not raw_text:
                continue
            if m.get("role") == "user":
                txt = raw_text[:600]
                role = "user"
            else:
                role = "model"
                if idx == last_model_idx:
                    clean_latest = self._strip_source_footer(raw_text)
                    txt = clean_latest[:1600] + ("…" if len(clean_latest) > 1600 else "")
                else:
                    txt = self._compact_history_reply(raw_text, max_chars=400)
            if txt:
                contents.append(types.Content(role=role, parts=[types.Part(text=txt)]))
        return contents

    def chat_stream(
        self,
        message: str,
        session_id: str = "default",
        model_override: str | None = None,
        workspace_context: dict[str, Any] | None = None,
        skill_slug: str | None = None,
    ) -> Generator[dict[str, Any], None, None]:
        """Luồng trả lời streaming: dữ liệu SQLite cục bộ (~3ms) + Gemini generate_content stream (~1s chữ đầu tiên)."""
        t_start = time.perf_counter()
        settings = get_settings()
        api_key = settings["api_key"]
        model = model_override if (model_override and model_override in VALID_MODEL_IDS) else settings["model"]

        if not api_key:
            fb = self._offline_fallback_response(message, session_id=session_id)
            for tr in fb["tool_traces"]:
                yield {"type": "trace", "trace": tr}
            yield {"type": "replace", "text": fb["reply"]}
            yield {
                "type": "done",
                "interaction_id": None,
                "mode": "offline_fallback",
                "model": "local-sqlite-search",
                "elapsed_sec": round(time.perf_counter() - t_start, 2),
                "suggested_followups": fb["suggested_followups"],
            }
            return

        # 0) Kiểm tra xem người dùng có chủ động dạy / yêu cầu ghi nhớ tri thức kho không -> lưu tức thì & đồng bộ lên Sheet AI_TriThuc
        explicit_fact = self.memory_engine.detect_explicit_remember(message)
        if explicit_fact:
            saved_res = self.memory_engine.remember(
                fact=explicit_fact,
                source_message=message,
                push_async=False,
            )
            rec = saved_res.get("record") or {}
            sync_info = saved_res.get("sheet_sync") or {}
            sync_note = (
                "Đã ghi trực tiếp lên tab **`AI_TriThuc`** trên Google Sheet!"
                if sync_info.get("ok")
                else "Đã lưu ngay vào bộ nhớ KhoAI *(cần dán hàm `doPost` trong `apps_script_memory_snippet.gs` vào Apps Script của Sheet để tự động ghi lên tab `AI_TriThuc`)*."
            )
            tr_mem = {
                "tool": "remember_warehouse_knowledge",
                "label": TOOL_LABELS_VN["remember_warehouse_knowledge"],
                "arguments": {"fact": explicit_fact},
                "summary": f"Đã lưu {rec.get('id', '')} ({rec.get('phan_loai', '')})",
            }
            yield {"type": "trace", "trace": tr_mem}
            reply_txt = (
                f"🧠 **Đã ghi nhớ kiến thức mới!**\n\n"
                f"- **Mã ghi nhớ:** `{rec.get('id', '')}` ({rec.get('phan_loai', '')})\n"
                f"- **Nội dung:** {rec.get('noi_dung', explicit_fact)}\n"
                f"- **Từ khóa khớp nhanh:** `{rec.get('tu_khoa', '')}`\n"
                f"- **Đồng bộ Google Sheet:** {sync_note}\n\n"
                "Từ giờ mỗi khi bạn hoặc đồng nghiệp hỏi liên quan, tôi sẽ tự động áp dụng thông tin này."
            )
            yield {"type": "delta", "text": reply_txt}
            self._remember_turn(session_id, message, reply_txt)
            yield {
                "type": "done",
                "interaction_id": None,
                "mode": "memory_saved",
                "model": "khoai-memory",
                "elapsed_sec": round(time.perf_counter() - t_start, 2),
                "suggested_followups": ["Xem các kiến thức KhoAI đã ghi nhớ"],
            }
            return

        # 0a) Xem danh sách các kiến thức AI đã tự học & ghi nhớ
        norm_check = strip_accents(message)
        if any(k in norm_check for k in ("kien thuc da nho", "da ghi nho", "xem tri nho", "xem ghi nho", "ai_trithuc", "ai trithuc", "da hoc duoc gi")):
            mems = self.memory_engine.list_memories(include_inactive=False)
            if not mems:
                txt = "🧠 Hiện chưa có kiến thức nào được ghi nhớ. Bạn chỉ cần nhắn **`Ghi nhớ: ...`** hoặc sửa thông tin trong lúc chat là tôi sẽ tự học và lưu vào tab **`AI_TriThuc`** ngay!"
            else:
                lines = [
                    f"### 🧠 Kiến thức KhoAI đã tự học & ghi nhớ ({len(mems)} mục)",
                    "| Mã | Phân loại | Nội dung ghi nhớ | Google Sheet |",
                    "|---|---|---|---|",
                ]
                for m in mems:
                    st = "✅ Đã lưu" if m.get("synced_to_sheet") else "⏳ Chờ đẩy"
                    lines.append(f"| `{m.get('id','')}` | {m.get('phan_loai','')} | {m.get('noi_dung','')} | {st} |")
                txt = "\n".join(lines)
            yield {"type": "delta", "text": txt}
            yield {
                "type": "done",
                "interaction_id": None,
                "mode": "memory_list",
                "model": "khoai-memory",
                "elapsed_sec": round(time.perf_counter() - t_start, 2),
                "suggested_followups": [],
            }
            return

        # 0b) Tự học ngầm nếu người dùng đang sửa sai AI hoặc bổ sung quy tắc kho trong lúc trò chuyện
        auto_learned = self.memory_engine.auto_learn_from_message(message)
        auto_learn_traces: list[dict[str, Any]] = []
        if auto_learned and auto_learned.get("saved"):
            rec = auto_learned["record"]
            auto_learn_traces.append(
                {
                    "tool": "remember_warehouse_knowledge",
                    "label": TOOL_LABELS_VN["remember_warehouse_knowledge"],
                    "arguments": {"fact": rec.get("noi_dung", "")},
                    "summary": f"Tự học {rec.get('id', '')} → Sheet AI_TriThuc",
                }
            )

        # 1) Phân luồng thông minh & Bộ nhớ đệm cho câu hỏi độc lập (kể cả từ lượt 2 trở đi)
        active_skill, effective_message = self._resolve_active_skill(message, skill_slug=skill_slug)
        norm_q = re.sub(r"\s+", " ", strip_accents(effective_message)).strip(" ?.!")
        has_ws_ctx = bool(workspace_context and workspace_context.get("available"))
        is_ws_query = has_ws_ctx and self._is_workspace_context_query(norm_q)
        is_followup = self._is_followup_reference(effective_message, session_id)
        is_general_q = (
            not is_followup
            and not is_ws_query
            and not active_skill
            and self._is_general_non_warehouse_query(effective_message, norm_q)
        )
        is_complex_analytical = False if is_general_q else self._is_complex_analytical_query(norm_q)
        cache_key = (f"{model}|{norm_q}", self._data_version())
        cached = self._answer_cache.get(cache_key) if (not is_followup and not is_ws_query and not active_skill) else None
        if cached and (time.time() - cached[2]) < 1800:
            for tr in cached[1]:
                yield {"type": "trace", "trace": tr}
            yield {"type": "delta", "text": cached[0]}
            self._remember_turn(session_id, message, cached[0])
            yield {
                "type": "done",
                "interaction_id": None,
                "mode": "cache",
                "model": model,
                "elapsed_sec": round(time.perf_counter() - t_start, 2),
                "suggested_followups": self._suggest_followups(message, cached[1]),
            }
            return

        client = self._get_client(api_key)

        # Câu hỏi kiến thức chung ngoài kho: trả lời trực tiếp tự nhiên như Gemini/ChatGPT, 0 tool calls, 0 dữ liệu kho!
        # Câu hỏi nối tiếp ngắn thuần ngày/tên (VD: "chấm công hôm nay" -> "ngày 22", "tăng ca Hải T12" -> "còn Thế Anh"):
        # kế thừa chủ đề từ lượt trước để định tuyến tức thì 100% chính xác; các câu nối tiếp/phân tích phức tạp khác trao toàn quyền tool-calling cho Gemini!
        inherited_fu_query = ""
        if is_followup and not is_general_q and not is_complex_analytical and not is_ws_query and not active_skill:
            inherited_fu_query = self._inherit_followup_topic(effective_message, session_id)
        # Chỉ bỏ qua fast-prefetch ở lượt nối tiếp khi câu hỏi thực sự phụ thuộc ngữ cảnh/đại từ của câu trả lời trước
        # (VD: "cái đó", "những mã trên", "vừa rồi", "giải thích thêm"); mọi câu hỏi độc lập mới ở lượt 2+
        # (VD: "hàng mombasa xuất được bao nhiêu", "phiếu 4900206043 thiếu bao nhiêu") vẫn chạy fast-prefetch chuẩn 100%!
        _msg_norm_fu = strip_accents(effective_message)
        _is_pronoun_followup = is_followup and not inherited_fu_query and any(
            k in _msg_norm_fu
            for k in (
                "cai do", "cai nay", "nhung cai", "o tren", "vua roi", "vua nay", "truoc do",
                "giai thich them", "noi ro hon", "chi tiet hon", "loc lai", "viet lai", "tom tat lai",
                "loai nay", "loai do", "ma nay", "ma do", "du an nay", "du an do", "phieu nay", "phieu do",
            )
        )
        if is_general_q or _is_pronoun_followup or is_complex_analytical or is_ws_query or active_skill:
            enriched_input, prefetched_traces = "", []
            collected: list[tuple[str, dict[str, Any]]] = []
        else:
            self._tl.collect = []
            try:
                enriched_input, prefetched_traces = self._fast_prefetch_context(inherited_fu_query or effective_message)
                collected = list(self._tl.collect)
            finally:
                self._tl.collect = None
        is_fast_direct = bool(prefetched_traces)

        # 2) Tối ưu tốc độ Turbo: mọi câu hỏi độc lập (kể cả ở lượt 2+ trong cùng phiên chat!) hoặc câu nối tiếp ngắn đã kế thừa chủ đề
        # và trích xuất đủ dữ liệu qua fast-path đều dùng oneshot gọn nhẹ; câu hỏi kiến thức chung ngoài kho dùng prompt đa năng tự nhiên (tools=None)!
        # Câu hỏi nối tiếp đại từ/phân tích phức tạp, bảng động mới nạp, Skill Plugin hoặc hỏi màn hình đang mở luôn mở đầy đủ công cụ.
        is_exact_oneshot = is_general_q or (
            is_fast_direct
            and not _is_pronoun_followup
            and not is_complex_analytical
            and not is_ws_query
            and not active_skill
        )
        needs_tools = not is_exact_oneshot
        user_text = enriched_input if is_fast_direct else effective_message
        if is_ws_query:
            ws_block = self._format_workspace_context_block(workspace_context, compact=False)
            if ws_block:
                user_text = f"{ws_block}\n\n{user_text}"
            ws_label = str(workspace_context.get("display_label") or workspace_context.get("window_title") or "Phiên làm việc")[:80]
            prefetched_traces.insert(
                0,
                {
                    "tool": "workspace_context",
                    "label": "🖥️ Đọc ngữ cảnh phiên làm việc đang mở",
                    "arguments": {"app_type": workspace_context.get("app_type", ""), "display_label": ws_label},
                    "summary": f"⚡ {ws_label}",
                },
            )
        if is_general_q:
            system_instruction = self._build_general_assistant_instruction()
        elif needs_tools:
            system_instruction = self._build_system_instruction()
        else:
            system_instruction = self._build_fast_direct_instruction()
        if active_skill:
            sk_name = str(active_skill.get("name") or active_skill.get("slug") or "Skill")
            sk_body = str(active_skill.get("content") or active_skill.get("body") or "").strip()
            sk_icon = str(active_skill.get("icon") or "⚡").strip()
            if sk_body:
                system_instruction += (
                    f"\n\n### [SKILL CHUYÊN SÂU ĐANG KÍCH HOẠT: {sk_name}]\n"
                    f"{sk_body}\n"
                )
            prefetched_traces.insert(
                0,
                {
                    "tool": "skill_plugin",
                    "label": f"{sk_icon} Skill: {sk_name}",
                    "arguments": {"slug": active_skill.get("slug", ""), "slash": active_skill.get("slash", "")},
                    "summary": f"⚡ Skill: {sk_name}",
                },
            )

        # Tự động nạp các kiến thức đã học liên quan từ bộ nhớ / tab AI_TriThuc (< 1ms) — bỏ qua cho câu hỏi kiến thức chung ngoài kho
        if not is_general_q:
            recall_query = message
            if is_followup:
                prior_users = [m["text"] for m in self.session_history_text.get(session_id, []) if m.get("role") == "user"]
                if prior_users:
                    recall_query = f"{prior_users[-1]} {message}"
            recalled_memories = self.memory_engine.recall(recall_query, top_k=6)
            if recalled_memories:
                mem_lines = "\n".join(
                    f"- [{m.get('phan_loai', 'Ghi nhớ')}] {m.get('noi_dung', '')}" for m in recalled_memories
                )
                system_instruction += (
                    "\n\n### KIẾN THỨC & QUY TẮC KHO ĐÃ HỌC TỪ NGƯỜI DÙNG (tab AI_TriThuc — BẮT BUỘC ƯU TIÊN ÁP DỤNG):\n"
                    f"{mem_lines}\n"
                )
        if needs_tools:
            system_instruction += (
                "\n- Nếu người dùng dạy quy tắc mới, định nghĩa mã hoặc sửa thông tin sai, hãy gọi công cụ `remember_warehouse_knowledge` để ghi nhớ lâu dài vào Google Sheet `AI_TriThuc`.\n"
            )

        candidate_models = [model]
        for fb_m in ("gemini-4-hydrogen", "gemini-3.5-flash-lite", "gemini-3.1-flash-lite"):
            if fb_m not in candidate_models:
                candidate_models.append(fb_m)
        now_ts = time.time()
        ready_models = [m for m in candidate_models if self._model_cooldown_until.get(m, 0.0) <= now_ts]
        cooled_models = [m for m in candidate_models if self._model_cooldown_until.get(m, 0.0) > now_ts]
        candidate_models = ready_models + cooled_models

        for tr in auto_learn_traces:
            yield {"type": "trace", "trace": tr}
        for tr in prefetched_traces:
            yield {"type": "trace", "trace": tr}

        def _extract_text_non_stream(mdl: str, conv: list[types.Content], gen_cfg: types.GenerateContentConfig) -> str:
            resp = client.models.generate_content(model=mdl, contents=conv, config=gen_cfg)
            cand = (resp.candidates or [None])[0]
            if not cand or not cand.content or not cand.content.parts:
                return ""
            return "".join(p.text for p in cand.content.parts if p.text and not p.thought).strip()

        last_exc: Exception | None = None
        use_deep = bool(is_complex_analytical or active_skill)
        for active_model in candidate_models:
            all_traces: list[dict[str, Any]] = list(prefetched_traces)
            cfg = types.GenerateContentConfig(
                system_instruction=system_instruction,
                max_output_tokens=8192,
                thinking_config=types.ThinkingConfig(
                    thinking_level=self._get_fast_generation_config(active_model, deep=use_deep, oneshot=is_exact_oneshot)["thinking_level"]
                ),
                tools=self._get_gc_tools() if needs_tools else None,
                automatic_function_calling=types.AutomaticFunctionCallingConfig(disable=True),
            )
            contents: list[types.Content] = [] if is_exact_oneshot else self._history_contents(session_id)
            contents.append(types.Content(role="user", parts=[types.Part(text=user_text)]))
            accumulated_text = ""
            emitted_any = False

            try:
                for _round in range(6):
                    calls: list[types.FunctionCall] = []
                    model_parts: list[types.Part] = []
                    round_text = ""
                    for chunk in client.models.generate_content_stream(model=active_model, contents=contents, config=cfg):
                        cand = (chunk.candidates or [None])[0]
                        if not cand or not cand.content or not cand.content.parts:
                            continue
                        for part in cand.content.parts:
                            model_parts.append(part)
                            if part.function_call:
                                calls.append(part.function_call)
                            elif part.text and not part.thought:
                                round_text += part.text
                                accumulated_text += part.text
                                emitted_any = True
                                yield {"type": "delta", "text": part.text}

                    if not calls:
                        break

                    # Nếu lượt gọi công cụ lỡ phát kèm vài ký tự vụn (vd "Ủ") -> bỏ đi để không ghép rác vào câu trả lời thật
                    if round_text:
                        accumulated_text = ""
                        emitted_any = False
                        yield {"type": "replace", "text": ""}

                    contents.append(types.Content(role="model", parts=model_parts))
                    resp_parts: list[types.Part] = []
                    for fc in calls:
                        fn_args = dict(fc.args or {})
                        tool_output, brief = self._execute_tool(fc.name, fn_args)
                        collected.append((fc.name, tool_output))
                        tr_obj = {
                            "tool": fc.name,
                            "label": TOOL_LABELS_VN.get(fc.name, fc.name),
                            "arguments": fn_args,
                            "summary": brief,
                        }
                        all_traces.append(tr_obj)
                        yield {"type": "trace", "trace": tr_obj}
                        resp_parts.append(
                            types.Part.from_function_response(
                                name=fc.name,
                                response={"result": self._compact_payload(tool_output, max_list=60)},
                            )
                        )
                    contents.append(types.Content(role="user", parts=resp_parts))

                # Nếu câu trả lời rỗng hoặc bị cắt cụt bất thường (< 12 ký tự, vd "Ủ") -> gọi lại non-stream (ổn định hơn stream) để lấy câu trả lời đầy đủ
                if len(accumulated_text.strip()) < 12:
                    final_cfg = types.GenerateContentConfig(
                        system_instruction=system_instruction,
                        max_output_tokens=8192,
                        thinking_config=types.ThinkingConfig(
                            thinking_level=self._get_fast_generation_config(active_model)["thinking_level"]
                        ),
                        tools=None,
                    )
                    retry_contents = list(contents)
                    if all_traces:
                        retry_contents.append(
                            types.Content(
                                role="user",
                                parts=[types.Part(text="Hãy tổng hợp và trả lời đầy đủ, tự nhiên dựa trên dữ liệu công cụ vừa lấy ở trên.")],
                            )
                        )
                    recovered = _extract_text_non_stream(active_model, retry_contents, final_cfg)
                    if len(recovered) >= 12:
                        accumulated_text = recovered
                        yield {"type": "replace", "text": accumulated_text}
                    else:
                        # Thử model dự phòng tiếp theo thay vì trả về câu cụt/rỗng
                        last_exc = RuntimeError(f"Model {active_model} trả về quá ngắn: {accumulated_text!r}")
                        continue

                # Gắn chân trang `📌 Nguồn dữ liệu:` 100% deterministic cho mọi câu hỏi có tra cứu dữ liệu kho/nhân sự/SOP (KHÔNG gắn cho câu hỏi chung ngoài kho)
                if not is_general_q and all_traces and "📌 **Nguồn dữ liệu:**" not in accumulated_text:
                    src_footer = self._build_source_attribution_footer(all_traces, collected)
                    if src_footer:
                        accumulated_text += src_footer
                        yield {"type": "delta", "text": src_footer}

                self._remember_turn(session_id, message, accumulated_text)
                if not is_followup and not is_ws_query and not active_skill:
                    if len(self._answer_cache) > 300:
                        self._answer_cache.clear()
                    self._answer_cache[cache_key] = (accumulated_text, all_traces, time.time())

                yield {
                    "type": "done",
                    "interaction_id": None,
                    "mode": "gemini",
                    "model": active_model,
                    "elapsed_sec": round(time.perf_counter() - t_start, 2),
                    "suggested_followups": self._suggest_followups(message, all_traces),
                }
                return
            except Exception as exc:
                last_exc = exc
                err_low = str(exc).lower()
                err_u = err_low.upper()
                is_rate_limited = any(tok in err_low for tok in ("429", "resource_exhausted", "quota"))
                if is_rate_limited:
                    cooldown = 900.0 if any(d in err_low for d in ("perday", "per_day", "daily", "requests per day")) else 120.0
                    self._model_cooldown_until[active_model] = time.time() + cooldown
                is_quota_or_missing = is_rate_limited or any(tok in err_u for tok in ("404", "NOT_FOUND", "INVALID_ARGUMENT"))
                # Thử phục hồi nhanh bằng non-stream nếu lỗi stream tạm thời (bỏ qua nếu 429/quota để chuyển model dự phòng ngay lập tức!)
                if not is_quota_or_missing and (all_traces or len(accumulated_text.strip()) < 30):
                    try:
                        final_cfg = types.GenerateContentConfig(
                            system_instruction=system_instruction,
                            thinking_config=types.ThinkingConfig(
                                thinking_level=self._get_fast_generation_config(active_model)["thinking_level"]
                            ),
                            tools=None,
                        )
                        recovered = _extract_text_non_stream(active_model, contents, final_cfg)
                        if len(recovered) >= 12:
                            if not is_general_q and all_traces and "📌 **Nguồn dữ liệu:**" not in recovered:
                                src_footer = self._build_source_attribution_footer(all_traces, collected)
                                if src_footer:
                                    recovered += src_footer
                            self._remember_turn(session_id, message, recovered)
                            yield {"type": "replace", "text": recovered}
                            yield {
                                "type": "done",
                                "interaction_id": None,
                                "mode": "gemini",
                                "model": active_model,
                                "elapsed_sec": round(time.perf_counter() - t_start, 2),
                                "suggested_followups": self._suggest_followups(message, all_traces),
                            }
                            return
                    except Exception:
                        pass
                # Chuyển sang model dự phòng tiếp theo thay vì dừng ở câu cụt
                continue

        err_msg = str(last_exc) if last_exc else "Unknown Gemini error"
        fb = self._offline_fallback_response(message, session_id=session_id, api_error=err_msg)
        for tr in fb["tool_traces"]:
            yield {"type": "trace", "trace": tr}
        yield {"type": "replace", "text": fb["reply"]}
        yield {
            "type": "done",
            "interaction_id": None,
            "mode": "offline_fallback",
            "model": "local-sqlite-search",
            "elapsed_sec": round(time.perf_counter() - t_start, 2),
            "suggested_followups": fb["suggested_followups"],
        }

    def _remember_turn(self, session_id: str, message: str, answer: str) -> None:
        hist = self.session_history_text.setdefault(session_id, [])
        hist.append({"role": "user", "text": message})
        hist.append({"role": "assistant", "text": answer[:2500]})
        if len(hist) > 16:
            self.session_history_text[session_id] = hist[-16:]

    def _create_stream_with_recovery(
        self,
        client: genai.Client,
        model: str,
        user_input: str,
        raw_message: str,
        system_instruction: str,
        gen_cfg: dict[str, Any],
        tools: list[dict[str, Any]] | None,
        prev_id: str | None,
        session_id: str,
    ):
        req_kwargs: dict[str, Any] = {
            "model": model,
            "system_instruction": system_instruction,
            "generation_config": gen_cfg,
            "stream": True,
        }
        if tools:
            req_kwargs["tools"] = tools

        if prev_id:
            try:
                return client.interactions.create(
                    previous_interaction_id=prev_id,
                    input=user_input,
                    **req_kwargs,
                )
            except Exception:
                self.session_interactions.pop(session_id, None)

        recent = self.session_history_text.get(session_id, [])
        if recent:
            context_str = "\n".join(
                f"{'Người dùng' if m['role'] == 'user' else 'Trợ lý'}: {m['text']}"
                for m in recent[-4:]
            )
            augmented_input = f"[Ngữ cảnh hội thoại gần đây]\n{context_str}\n\n{user_input}"
        else:
            augmented_input = user_input

        return client.interactions.create(
            input=augmented_input,
            **req_kwargs,
        )

    def _suggest_followups(self, message: str, traces: list[dict[str, Any]]) -> list[str]:
        used_tools = {t["tool"] for t in traces}
        norm = strip_accents(message)
        suggestions: list[str] = []

        if "search_materials" in used_tools or "vat tu" in norm or "ton kho" in norm:
            suggestions.append("Liệt kê các vật tư đang dưới mức tồn tối thiểu cần nhập gấp")
            suggestions.append("Những phiếu nhập/xuất nào gần đây có liên quan đến vật tư này?")
        if "query_slips" in used_tools or "phieu" in norm:
            suggestions.append("Xem chi tiết vật tư trong các phiếu đang xử lý hoặc chờ duyệt hôm nay")
            suggestions.append("Thống kê tổng số lượng và giá trị phiếu theo từng loại phiếu")
        if "search_staff" in used_tools or "nhan su" in norm or "ca" in norm:
            suggestions.append("Ai đang phụ trách vận hành xe nâng và QC kiểm hàng ca sáng?")
            suggestions.append("Thống kê số lượng phiếu đã lập của từng nhân sự kho")
        if "search_sop_documents" in used_tools or "quy trinh" in norm:
            suggestions.append("Khi hàng nhập kho thiếu chứng chỉ CO/CQ thì xử lý thế nào?")
            suggestions.append("Quy định xử lý sự cố tràn đổ hóa chất tại Khu B ra sao?")

        if len(suggestions) < 3:
            defaults = [
                "Tổng quan tình hình kho hôm nay có gì cần chú ý?",
                "Tra cứu danh sách phiếu đang chờ duyệt và đang xử lý",
                "Kiểm tra các lô sơn và hóa chất sắp hết hạn sử dụng (FEFO)",
            ]
            for d in defaults:
                if d not in suggestions:
                    suggestions.append(d)
        return suggestions[:3]

    # -------------------- CHẾ ĐỘ TRA CỨU CỤC BỘ DỰ PHÒNG (KHI CHƯA NHẬP API KEY) --------------------

    def _offline_fallback_response(
        self,
        message: str,
        session_id: str = "default",
        api_error: str | None = None,
    ) -> dict[str, Any]:
        """Trả lời tra cứu kho trực tiếp từ SQLite & SOP ngay cả khi chưa cấu hình GEMINI_API_KEY."""
        norm = strip_accents(message)
        traces: list[dict[str, Any]] = []
        sections: list[str] = []

        if api_error:
            sections.append(
                f"> ⚠️ **Không thể kết nối Gemini API** (`{api_error[:160]}`). Hệ thống đang tự động chuyển sang **Chế độ Tra cứu Trực tiếp Dữ liệu Kho** để không làm gián đoạn công việc của bạn."
            )
        else:
            sections.append(
                "> 💡 **Chế độ Tra cứu Nội bộ Nhanh** (Chưa cài đặt `GEMINI_API_KEY`). Bạn vẫn có thể tra cứu số liệu thật từ Excel/Google Sheets & SOP bên dưới, hoặc bấm nút **⚙️ Cấu hình AI** ở góc trên để kích hoạt trí tuệ nhân tạo **Gemini 4** suy luận tự nhiên!"
            )

        # 1. Phát hiện mã phiếu cụ thể (VD: PXK-2026-004, PNK-2026-006, PKK-2026-001, PDC-2026-001)
        slip_code_match = re.search(r"\b(p[nxdk][kc][-_]?\d{4}[-_]?\d+)\b", norm)
        if slip_code_match:
            code = slip_code_match.group(1).upper().replace("_", "-")
            details = self.data_engine.get_slip_details(code)
            traces.append(
                {
                    "tool": "get_slip_details",
                    "label": TOOL_LABELS_VN["get_slip_details"],
                    "arguments": {"slip_code_or_material": code},
                    "summary": f"Truy xuất chi tiết phiếu {code}",
                }
            )
            headers = details.get("slip_headers", [])
            lines = details.get("line_items", [])
            if headers:
                h = headers[0]
                val_fmt = f"{int(h.get('tong_gia_tri_vnd') or 0):,}".replace(",", ".")
                sections.append(
                    f"### 🧾 Thông tin Phiếu `{h['ma_phieu']}` ({h['loai_phieu']})\n"
                    f"- **Ngày giờ lập:** {h['ngay_lap']} lúc {h['gio_lap']} | **Trạng thái:** **{h['trang_thai']}**\n"
                    f"- **Người lập:** {h['nguoi_lap']} (`{h['ma_nv_lap']}`) | **Người duyệt:** {h['nguoi_duyet']}\n"
                    f"- **Đối tác / Bộ phận:** {h['doi_tac_bo_phan']} | **Khu vực:** {h['khu_vuc_kho']}\n"
                    f"- **Tổng giá trị:** {val_fmt} VNĐ | **Ghi chú:** {h['ghi_chu']}"
                )
            if lines:
                tbl = [
                    "| Mã VT | Tên Vật Tư | ĐVT | SL Yêu cầu | SL Thực tế | Vị trí kệ | Số Lô | Tình trạng |",
                    "|---|---|---|---:|---:|---|---|---|",
                ]
                for ln in lines:
                    tbl.append(
                        f"| `{ln.get('ma_vt','')}` | {ln.get('ten_vt','')} | {ln.get('don_vi','')} | {ln.get('sl_yeu_cau',0)} | **{ln.get('sl_thuc_te',0)}** | `{ln.get('vi_tri_ke','')}` | `{ln.get('lo_hang','')}` | {ln.get('tinh_trang_hang','')} |"
                    )
                sections.append("#### Chi tiết vật tư trong phiếu:\n" + "\n".join(tbl))

        # 2. Câu hỏi về Quy trình / SOP / An toàn / Xe nâng / FIFO / FEFO / CO CQ / Tràn đổ
        if any(
            kw in norm
            for kw in (
                "quy trinh", "sop", "noi quy", "an toan", "pccc", "xe nang",
                "fifo", "fefo", "co/cq", "co cq", "tran do", "hu hong", "lech ton", "kiem ke",
            )
        ):
            sop_res = self.sop_engine.search(message, top_k=2)
            traces.append(
                {
                    "tool": "search_sop_documents",
                    "label": TOOL_LABELS_VN["search_sop_documents"],
                    "arguments": {"query": message},
                    "summary": f"Tìm thấy {len(sop_res['results'])} mục quy trình SOP",
                }
            )
            if sop_res["results"]:
                sections.append("### 📖 Quy trình vận hành kho liên quan (SOP)")
                for r in sop_res["results"]:
                    sections.append(f"**{r['doc_title']} — {r['section_heading']}** *(Nguồn: `{r['filename']}`)*\n\n{r['content']}")

        # 3. Câu hỏi về Nhân sự / Ca trực / Thủ kho / Liên hệ
        if any(kw in norm for kw in ("nhan su", "nhan vien", "thu kho", "truong kho", "ca sang", "ca chieu", "truc", "dien thoai", "lien he", "ai phu trach")):
            shift_filter = "Ca Sáng" if "ca sang" in norm else ("Ca Chiều" if "ca chieu" in norm else "")
            zone_filter = ""
            for z in ("Khu A", "Khu B", "Khu C", "Khu D"):
                if strip_accents(z) in norm:
                    zone_filter = z
                    break
            st_res = self.data_engine.search_staff(shift=shift_filter, zone=zone_filter)
            traces.append(
                {
                    "tool": "search_staff",
                    "label": TOOL_LABELS_VN["search_staff"],
                    "arguments": {"shift": shift_filter, "zone": zone_filter},
                    "summary": f"Tra cứu {st_res.get('matched_count', 0)} nhân sự",
                }
            )
            staff_list = st_res.get("staff", [])
            if staff_list:
                tbl = [
                    "| Mã NV | Họ và Tên | Chức vụ | Khu vực phụ trách | Ca hôm nay | Liên hệ (SĐT / Ext) | Trạng thái |",
                    "|---|---|---|---|---|---|---|",
                ]
                for s in staff_list:
                    tbl.append(
                        f"| `{s['ma_nv']}` | **{s['ho_ten']}** | {s['chuc_vu']} | {s['khu_vuc_phu_trach']} | {s['ca_lam_viec_hom_nay']} | {s['so_dien_thoai']} ({s['so_noi_bo']}) | {s['trang_thai_lam_viec']} |"
                    )
                sections.append(f"### 👷 Danh sách Nhân sự Kho ({len(staff_list)} người)\n" + "\n".join(tbl))

        # 4. Câu hỏi về Số lượng phiếu / Danh sách phiếu nhập - xuất - chờ duyệt
        if not slip_code_match and any(kw in norm for kw in ("phieu", "nhap kho", "xuat kho", "dieu chuyen", "cho duyet", "dang xu ly", "hom nay")):
            s_type = ""
            if "nhap kho" in norm or "phieu nhap" in norm:
                s_type = "Nhập kho"
            elif "xuat kho" in norm or "phieu xuat" in norm:
                s_type = "Xuất kho"
            elif "dieu chuyen" in norm:
                s_type = "Điều chuyển"

            s_status = ""
            if "cho duyet" in norm:
                s_status = "Chờ duyệt"
            elif "dang xu ly" in norm:
                s_status = "Đang xử lý"

            d_from = "2026-12-16" if "hom nay" in norm else ""
            sl_res = self.data_engine.query_slips(slip_type=s_type, status=s_status, date_from=d_from)
            traces.append(
                {
                    "tool": "query_slips",
                    "label": TOOL_LABELS_VN["query_slips"],
                    "arguments": {"slip_type": s_type, "status": s_status, "date_from": d_from},
                    "summary": f"Khớp {sl_res.get('total_matched', 0)} phiếu kho",
                }
            )
            slips = sl_res.get("slips", [])
            val_total = f"{int(sl_res.get('total_value_vnd') or 0):,}".replace(",", ".")
            sections.append(
                f"### 🧾 Thống kê Phiếu Kho: **{sl_res.get('total_matched', 0)} phiếu** (Tổng giá trị: **{val_total} VNĐ**)"
            )
            if slips:
                tbl = [
                    "| Mã Phiếu | Loại | Ngày lập | Người lập | Đối tác / Bộ phận | Giá trị (VNĐ) | Trạng thái |",
                    "|---|---|---|---|---|---:|---|",
                ]
                for p in slips[:15]:
                    v_str = f"{int(p.get('tong_gia_tri_vnd') or 0):,}".replace(",", ".")
                    tbl.append(
                        f"| `{p['ma_phieu']}` | {p['loai_phieu']} | {p['ngay_lap']} {p['gio_lap']} | {p['nguoi_lap']} | {p['doi_tac_bo_phan']} | {v_str} | **{p['trang_thai']}** |"
                    )
                sections.append("\n".join(tbl))

        # 5. Câu hỏi về Vật tư / Tồn kho / Sắp hết hàng / Kệ
        if any(kw in norm for kw in ("vat tu", "ton kho", "sap het", "nhap gap", "can date", "vi tri", "ke ", "bu long", "que han", "son", "day cap", "gang tay", "vong bi", "dau")):
            only_low = any(kw in norm for kw in ("sap het", "nhap gap", "duoi dinh muc", "canh bao", "thap", "can date"))
            kw_clean = "" if only_low else message
            for noise in ("tra cuu", "kiem tra", "tim", "vat tu", "ton kho", "con bao nhieu", "o dau", "vi tri"):
                kw_clean = re.sub(rf"\b{noise}\b", " ", strip_accents(kw_clean))
            kw_clean = kw_clean.strip()
            vt_res = self.data_engine.search_materials(keyword=kw_clean, only_low_stock=only_low)
            traces.append(
                {
                    "tool": "search_materials",
                    "label": TOOL_LABELS_VN["search_materials"],
                    "arguments": {"keyword": kw_clean, "only_low_stock": only_low},
                    "summary": f"Tìm thấy {vt_res.get('matched_count', 0)} vật tư",
                }
            )
            items = vt_res.get("items", [])
            if items:
                tbl = [
                    "| Mã VT | Tên Vật Tư | ĐVT | Tồn Hiện Tại | Tồn Tối Thiểu | Vị trí Kệ | Hạn dùng | Trạng thái |",
                    "|---|---|---|---:|---:|---|---|---|",
                ]
                for it in items[:20]:
                    tbl.append(
                        f"| `{it['ma_vt']}` | **{it['ten_vt']}** | {it['don_vi']} | **{it['ton_hien_tai']}** | {it['ton_toi_thieu']} | `{it['vi_tri_ke']}` | {it['han_su_dung']} | {it['trang_thai']} |"
                    )
                sections.append(f"### 📦 Kết quả Vật tư & Tồn kho ({len(items)} mặt hàng)\n" + "\n".join(tbl))

        # 6. Nếu câu hỏi chung hoặc thuộc các Sheet khác -> Tổng quan hoặc Quét toàn bộ các Sheet
        if len(sections) <= 1:
            fuzzy = self.data_engine.fuzzy_search_all_sheets(message)
            if fuzzy.get("matches_by_sheet"):
                traces.append(
                    {
                        "tool": "fuzzy_search_all_sheets",
                        "label": TOOL_LABELS_VN["fuzzy_search_all_sheets"],
                        "arguments": {"query": message},
                        "summary": f"Khớp trên {fuzzy['sheets_matched']} sheet",
                    }
                )
                for match in fuzzy["matches_by_sheet"]:
                    rows = match["matched_rows"]
                    cols = list(rows[0].keys())[:7]
                    header = "| " + " | ".join(cols) + " |"
                    sep = "| " + " | ".join(["---"] * len(cols)) + " |"
                    body = [
                        "| " + " | ".join(str(r.get(c, "") or "") for c in cols) + " |"
                        for r in rows[:10]
                    ]
                    sections.append(
                        f"### 🗂️ Kết quả từ Sheet `{match['sheet_name']}` (`{match['source_file']}`)\n"
                        + "\n".join([header, sep, *body])
                    )
            else:
                ov = self.data_engine.get_dashboard_summary(sop_count=len(self.sop_engine.list_documents()))
                traces.append(
                    {
                        "tool": "get_warehouse_overview",
                        "label": TOOL_LABELS_VN["get_warehouse_overview"],
                        "arguments": {},
                        "summary": "Lấy chỉ số tổng quan kho",
                    }
                )
                mat = ov.get("materials") or {}
                slp = ov.get("slips") or {}
                stf = ov.get("staff") or {}
                val_inv = f"{int(mat.get('total_inventory_value_vnd') or 0):,}".replace(",", ".")
                sections.append(
                    "### 📊 Tổng quan Hoạt động Kho hiện tại\n"
                    f"- **Danh mục Vật tư:** **{mat.get('total_sku', 0)}** mã vật tư | Cảnh báo cần nhập/sắp hết: **{mat.get('low_stock_count', 0)}** mã | Tổng giá trị tồn: **{val_inv} VNĐ**\n"
                    f"- **Phiếu Kho:** Tổng **{slp.get('total_slips', 0)}** phiếu (Đang xử lý / Chờ duyệt / Tạm hoãn: **{slp.get('pending_count', 0)}** phiếu)\n"
                    f"- **Nhân sự Kho:** **{stf.get('active_on_shift', 0)} / {stf.get('total_staff', 0)}** nhân sự đang trực làm việc\n"
                    f"- **Tài liệu Quy trình (SOP):** **{ov.get('sop_documents_count', 0)}** bộ quy trình chuẩn"
                )

        return {
            "reply": "\n\n".join(sections),
            "interaction_id": None,
            "mode": "offline_fallback",
            "model": "local-sqlite-search",
            "tool_traces": traces,
            "suggested_followups": self._suggest_followups(message, traces),
        }
