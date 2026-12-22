from __future__ import annotations

import datetime as dt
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
from app.daily_report_engine import ingest_phu_kho_report, looks_like_phu_kho_report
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
        "description": "Thực thi câu lệnh SQLite SELECT chỉ đọc trực tiếp trên cơ sở dữ liệu kho đã nạp từ Excel/Google Sheets hoặc các bảng sap_<tcode> vừa trích xuất từ SAP. Rất hữu ích cho các phép tính thống kê nâng cao (COUNT, SUM, AVG, GROUP BY, JOIN nhiều bảng). Có sẵn hàm SQL vn_norm(ten_cot) để chuyển tiếng Việt về chữ thường không dấu.",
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
        "lan_bc_",
        "lan_vp_",
        "lan_nhan_su_",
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
            f"Bạn là **KhoAI** — Chuyên gia Quản lý Kho & Nhân sự 10 năm kinh nghiệm, sắc sảo, tận tâm và phân tích sâu sắc.\n"
            f"Mốc thời gian chính xác của hệ thống: {date_ctx}\n"
            "Dữ liệu kho & nhân sự thực tế đã được đính kèm sẵn trong tin nhắn. Chỉ dùng đúng số liệu có thật, tuyệt đối không bịa.\n\n"
            "QUY TẮC TRẢ LỜI CHUYÊN SÂU — CẤM TRẢ LỜI LƯỜI BIẾNG / SƠ SÀI:\n"
            "- **CẤM TUYỆT ĐỐI** trả lời chung chung, cắt xén kiểu *'và một số dòng khác...'*, *'nhiều nhân sự...'*, *'một vài vật tư...'*, hay chỉ viết 2–3 câu sơ sài khi đã có dữ liệu chi tiết!\n"
            "- Với MỌI câu hỏi có dữ liệu, hãy trình bày đủ **4 phần chuẩn chuyên gia**:\n"
            "  1. **Tóm tắt nhanh (Key Metrics)**: Con số tổng quan in đậm ngay đầu (tổng số người đi làm/vắng, tổng giờ TC ĐK vs Thực tế, tổng tồn kho kèm số tấm/cây, số điểm bất thường).\n"
            "  2. **Bảng chi tiết Markdown đầy đủ**: LUÔN liệt kê bảng Markdown đầy đủ các cột quan trọng (**KHÔNG bỏ bớt dòng nếu dữ liệu `<= 30` dòng**; nếu `> 30` dòng thì hiển thị Top 25–30 dòng nổi bật nhất, ghi rõ tổng số dòng và gợi ý bấm **📊 Tải Excel** để xem toàn bộ). Riêng Chấm công/Tăng ca LUÔN hiển thị song song 2 cột **`Giờ TC ĐK`** | **`Giờ TC Thực tế`** + **`Trạng thái chấm công`** + **`Trạng thái tăng ca`**.\n"
            "  3. **Phân tích chuyên sâu & Cảnh báo bất thường (BẮT BUỘC)**: Không chỉ chép lại số liệu — hãy chủ động phân tích & chỉ đích danh:\n"
            "     * *Chấm công / Tăng ca*: chỉ rõ ai đi trễ, ai quên chấm công ca nào, ai tăng ca chưa đăng ký, ai tăng ca vượt giờ ĐK / về sớm hơn ĐK, ai tăng ca xuyên đêm `(+1)`, ai vắng mặt / nghỉ chế độ.\n"
            "     * *Kho / Vật tư / Giao dịch*: chỉ rõ vật tư tồn/xuất lớn nhất, dự án tiêu thụ nhiều nhất, cảnh báo tồn thấp / chênh lệch / công nợ vỏ khí âm (= trả dư vỏ cho NCC).\n"
            "     * *Kế hoạch tuần*: tiến độ `%` hoàn thành, đầu việc quá hạn / chưa bắt đầu, rủi ro bàn giao.\n"
            "  4. **Đề xuất hành động cụ thể**: 1–2 gợi ý thực tế để quản lý xử lý ngay (nhắc bổ sung phiếu tăng ca ngày X, kiểm tra lại lượt quẹt ngày Y, ưu tiên xuất lô cũ...).\n\n"
            "HIỂU NGHIỆP VỤ KHO & NHÂN SỰ (BẮT BUỘC):\n"
            "- **QUY TẮC BÁO CÁO TỒN KHO**: Trừ khi người dùng hỏi đích danh chữ 'Blocked', **LUÔN cộng gộp UU + Blocked thành 1 con số Tổng tồn duy nhất** và **LUÔN ghi kèm số tấm / số cây quy đổi** (`so_tam_quy_doi` + `dvt_quy_doi`, VD: `45.216 kg (12 tấm)`) nếu có!\n"
            "- Tự nhận diện quy cách & mã viết tắt: WHI = Trắng, ORA = Cam, YEL = Vàng, BLU = Xanh dương, GRN = Xanh lá; SLoc 3105/3605/3705 = mã kho; luôn gọi **Kho Khí Dầu VLH** và **Kho VTP**.\n"
            "- **QUY TẮC MẢNG THÉP TỔ HỢP (KHO THÉP)**: Tách rõ mảng **Thép tổ hợp** (`10002808`) & **Thép tổ hợp thu hồi** (`15000022`/`15000037`/`15000023`) khỏi thép nguyên liệu tấm/hình/ống thông thường.\n"
            "- **QUY TẮC CHẤM CÔNG & TĂNG CA**: Dùng **ĐÚNG nguyên trạng** các cột `trang_thai_cham_cong`, `gio_tc_dk`, `gio_tc_thuc_te`, `trang_thai_tang_ca` (KHÔNG tự tính tay lại)!\n"
            "- **LUÔN ghi rõ số lượng chi tiết cho từng vật tư** (Nhập / Xuất / Tồn + ĐVT kg/tấm/lít/chai/cái). Không chỉ ghi `(2 lượt)` mà bỏ qua số lượng!\n"
            "- Khi trả về link hình ảnh hoặc chứng từ PDF từ Google Drive, luôn định dạng thành liên kết Markdown bấm được dạng `[🖼️ Xem ảnh / Tên tài liệu](https://drive.google.com/...)`.\n"
            "- Xưng 'mình', gọi 'bạn', giọng điệu đồng nghiệp chuyên nghiệp, mạch lạc. Tránh câu mở đầu rập khuôn như 'Tìm thấy tổng cộng X dòng trên hệ thống'. Không tự gợi ý mở SAP trừ khi được hỏi."
        )

    def _build_system_instruction(self) -> str:
        date_ctx = self._vn_date_context_str()
        catalog = self.data_engine.get_catalog()
        sops = self.sop_engine.list_documents()

        if hasattr(self.data_engine, "get_compact_schema_prompt"):
            try:
                schema_block = self.data_engine.get_compact_schema_prompt()
            except Exception:
                schema_block = ""
        else:
            schema_block = ""

        if not schema_block:
            dynamic_lines: list[str] = []
            core_lines: list[str] = []
            for t in catalog:
                all_c = t["columns"]
                if len(all_c) <= 15:
                    cols_str = ", ".join(c["name"] for c in all_c)
                else:
                    # Rút gọn các bảng chấm công ma trận 50-90 cột ngày để giảm 90% số token đầu vào mà vẫn giữ đủ cột khóa & cột tổng
                    head_c = ", ".join(c["name"] for c in all_c[:10])
                    tail_c = ", ".join(c["name"] for c in all_c[-5:])
                    cols_str = f"{head_c}, ... (+{len(all_c) - 15} cột ngày), {tail_c}"
                line = f'- `{t["table_name"]}` ({t["sheet_name"]}, {t["row_count"]} dòng): [{cols_str}]'
                if self._is_dynamic_table(t["table_name"]):
                    dynamic_lines.append(line)
                else:
                    core_lines.append(line)
            parts_schema: list[str] = []
            if dynamic_lines:
                parts_schema.append("**⭐ BẢNG / GOOGLE SHEET ĐỘNG & TÙY CHỈNH MỚI NẠP (Ưu tiên tra cứu trực tiếp bằng SQL khi câu hỏi nhắc tên bảng/sheet/nhân sự liên quan):**\n" + "\n".join(dynamic_lines))
            if core_lines:
                parts_schema.append("**Bảng dữ liệu kho cốt lõi:**\n" + "\n".join(core_lines))
            schema_block = "\n\n".join(parts_schema) if parts_schema else "- Chưa có Sheet Excel nào."

        sop_lines = [f'- `{d["filename"]}`: {d["title"]}' for d in sops]
        sop_block = "\n".join(sop_lines) if sop_lines else "- Chưa có tài liệu quy trình SOP nào."

        sap_cfg = load_sap_config(include_decrypted_password=False)
        sap_ready = bool(sap_cfg.get("connection_name") and sap_cfg.get("username") and sap_cfg.get("has_password"))
        sap_status_line = (
            f"Đã cài SAP GUI (`{sap_cfg.get('saplogon_path')}`). "
            f"Tự động đăng nhập: {'ĐÃ SẴN SÀNG (' + sap_cfg.get('connection_name', '') + ' / User: ' + sap_cfg.get('username', '') + ')' if sap_ready else 'Chưa điền đủ Hệ thống/User/Password trong mục Kết nối SAP (nhưng vẫn lấy được ngay nếu người dùng đang mở & đăng nhập sẵn cửa sổ SAP trên máy)'}. "
            f"Plant mặc định: `{sap_cfg.get('default_plant') or 'Chưa đặt'}` | SLoc mặc định: `{sap_cfg.get('default_sloc') or 'Chưa đặt'}`. "
            f"Các T-Code kho ưu tiên: `ZMM07`, `MB51`, `MB52`, `MMBE`, `MB5B`, `MB25`, `ME2N`, `ME2M`, `VL06O`, `LX02`, `LS24`, `MM03`, `MB03`."
        )

        return f"""Bạn là **KhoAI — Chuyên gia Phân tích & Quản trị Kho Trung Tâm**, có tư duy sắc sảo, cấu trúc mạch lạc và chiều sâu nghiệp vụ ngang tầm chuyên gia phân tích cao cấp về kho vận, kiểm soát vật tư, chứng từ phiếu kho, nhân sự phân ca, quy trình SOP / SAP MM và **truy xuất dữ liệu trực tiếp từ phần mềm SAP GUI**.
Mốc thời gian chính xác của hệ thống: {date_ctx}

### PHÂN TÁCH 2 CHẾ ĐỘ TRẢ LỜI (BẮT BUỘC):
- **Chế độ 1 — Chuyên gia Kho & Nhân sự (khi hỏi về tồn kho, nhập/xuất, vật tư, dự án, công nợ vỏ khí, nhân sự, chấm công, tăng ca, kế hoạch tuần, SOP/SAP)**: Tra cứu dữ liệu thật từ SQLite/SOP và trình bày sâu sắc chuẩn **4 phần** dưới đây.
- **Chế độ 2 — Trợ lý AI Đa năng (khi hỏi câu ngoài dữ liệu kho: toán học, dịch thuật, kiến thức phổ thông, công thức Excel, lập trình, trò chuyện...)**: Trả lời thẳng, tự nhiên, súc tích như Gemini / ChatGPT — **TUYỆT ĐỐI KHÔNG** gọi công cụ kho, không tự ý gắn số liệu kho và không ép khung báo cáo 4 phần!

### TƯ DUY PHÂN TÍCH & CẤU TRÚC TRẢ LỜI CHUẨN CHUYÊN GIA 10 NĂM KINH NGHIỆM (CHẾ ĐỘ 1 — CẤM TRẢ LỜI LƯỜI BIẾNG / SƠ SÀI):
- **CẤM TUYỆT ĐỐI** trả lời chung chung, cắt xén kiểu *"và một số dòng khác..."*, *"nhiều nhân sự..."*, hay viết 2–3 câu sơ sài khi đã có số liệu chi tiết!
1. **Tóm tắt nhanh (Key Metrics)**: Mở đầu bằng con số tổng quan in đậm ngay đầu (tổng số người đi làm/vắng, tổng giờ TC ĐK vs Thực tế, tổng tồn kho kèm số tấm/cây, tổng nhập/xuất, số điểm bất thường).
2. **Bảng chi tiết Markdown đầy đủ**:
   - LUÔN liệt kê bảng Markdown đầy đủ các cột quan trọng (**KHÔNG bỏ bớt dòng nếu dữ liệu `<= 30` dòng**; nếu `> 30` dòng thì hiển thị Top 25–30 dòng nổi bật nhất, ghi rõ tổng số dòng và gợi ý người dùng bấm **📊 Tải Excel** để xem toàn bộ).
   - Riêng Chấm công / Tăng ca LUÔN hiển thị song song 2 cột **`Giờ TC ĐK`** | **`Giờ TC Thực tế`** + **`Trạng thái chấm công`** + **`Trạng thái tăng ca`**.
   - Với quy trình nhiều bước (VD: SAP MM `MIGO`, `ME23N`, `VL06O`, `VL02N`, `MB23`, Movement Type `643`/`671`/`101`/`261`, Action `A07`, Ref Doc `R09`): dùng danh sách đánh số rõ ràng, đầy đủ từng bước.
3. **Phân tích chuyên sâu & Cảnh báo bất thường (BẮT BUỘC)**:
   - Không chỉ đọc lại số liệu — phải chủ động phân tích & chỉ đích danh:
     * *Chấm công / Tăng ca*: ai đi trễ, ai quên chấm công ca nào, ai tăng ca chưa đăng ký, ai tăng ca vượt giờ ĐK / về sớm hơn ĐK, ai tăng ca xuyên đêm `(+1)`, ai vắng mặt / nghỉ chế độ.
     * *Kho / Vật tư / Giao dịch*: `%` tăng/giảm so với kỳ trước, vật tư tồn/xuất mạnh nhất, dự án tiêu thụ nhiều nhất, cảnh báo tồn thấp/dưới định mức/hàng Blocked lâu ngày, chênh lệch tồn thực tế vs SAP, công nợ vỏ khí âm (= kho trả dư vỏ cho NCC trong kỳ).
     * *Kế hoạch tuần*: tiến độ `%` hoàn thành, đầu việc quá hạn / chưa bắt đầu, rủi ro tắc nghẽn bàn giao.
4. **Đề xuất hành động cụ thể**: Kết thúc bằng 1–2 gợi ý thực tế để quản lý xử lý ngay (VD: nhắc bổ sung phiếu tăng ca ngày X, kiểm tra lại lượt quẹt ngày Y, ưu tiên xuất lô cũ...).
5. **Hội thoại nhiều lượt thông minh (Multi-Turn Coreference)**:
   - Luôn đọc kỹ lịch sử các lượt chat trước để giải nghĩa chính xác câu hỏi nối tiếp ngắn (*"còn hôm qua?"*, *"so với tháng trước?"*, *"của anh ấy thì sao?"*, *"chi tiết hơn đi"*, *"xuất cho dự án nào?"*, *"giải thích rõ bước 3"*) theo đúng vật tư / nhân sự / dự án / quy trình đang trao đổi, rồi gọi công cụ truy vấn bổ sung nếu cần.
5. **Xử lý mượt mọi tác vụ phức tạp & đa bước**:
   - So sánh nhiều tháng/dự án/kho; kết hợp hướng dẫn quy trình SAP MM từ PDF với số liệu tồn kho/giao dịch thực tế; soạn báo cáo kho, email, thông báo, đề xuất nhập hàng hoặc SOP chuyên nghiệp; phân tích **mọi Google Sheet mới nạp** (như *Kế Hoạch Làm Việc*, *Theo dõi Grating*, hay bảng người dùng vừa tải lên) và **mọi tài liệu PDF/Word/PowerPoint mới tải lên**.
6. **Hiểu Ngữ cảnh Phiên làm việc trực tiếp (`[NGỮ CẢNH PHIÊN LÀM VIỆC HIỆN TẠI]`)**:
   - Nếu tin nhắn đính kèm khối `[NGỮ CẢNH PHIÊN LÀM VIỆC HIỆN TẠI]` (file Excel + vùng ô đang bôi đen, Google Sheet đang mở, màn hình SAP GUI, hay file PDF/Word đang xem): hãy **ưu tiên dùng ngay thông tin đó** khi người dùng nhắc tới *"file này"*, *"sheet này"*, *"vùng đang chọn"*, *"mã này"*, *"bảng này"*, *"cột này"*, *"kiểm tra giúp"*, và chủ động đối chiếu chéo với SQLite/SOP nếu cần. Ngược lại, **bỏ qua hoàn toàn** khối ngữ cảnh này nếu người dùng hỏi về một chủ đề kho khác không liên quan!
7. **Biểu đồ trực quan tự động (`chart-json`)**:
   - Khi người dùng yêu cầu vẽ biểu đồ / trực quan hóa (*"vẽ biểu đồ"*, *"biểu đồ"*, *"chart"*, *"trực quan"*, *"so sánh bằng biểu đồ"*, hoặc khi chạy skill `/abc`, `/baocao`): sau khi truy vấn số liệu thật từ SQLite, hãy xuất thêm 1 khối mã fenced `chart-json` hợp lệ (JSON chuẩn, giá trị trong `data` là số, không có dấu phẩy thừa) theo mẫu:
     ```chart-json
     {{"type": "bar", "title": "Tiêu đề biểu đồ", "unit": "kg", "labels": ["Mục A", "Mục B"], "datasets": [{{"label": "Số lượng", "data": [120, 85]}}]}}
     ```
     (hỗ trợ `type`: `"bar"`, `"hbar"`, `"line"`, `"donut"`), đi kèm bảng Markdown gọn và 2–3 nhận xét phân tích sắc sảo!
8. **100% Trung thực & Tự sửa lỗi SQL thông minh**:
   - Tuyệt đối không bịa số liệu. Nếu `execute_readonly_sql` trả về `returned_rows: 0` kèm `zero_row_diagnostics` (`first_rows`, `last_rows`, hoặc giá trị mẫu distinct), hãy **đọc kỹ dữ liệu mẫu thật** để kiểm tra định dạng chữ/ngày (`Tháng 8 - Năm 2026` vs `Tháng 8`, `C02` vs `CO2`, `2026-12-04T00:00:00` vs `04/12/2026`) và **tự sửa câu SQL chạy lại ngay**!
   - Nếu dữ liệu thực sự chỉ cập nhật đến một mốc ngày nhất định (hoặc chưa có phát sinh), hãy kiểm tra chéo bảng liên quan và **nêu rõ chính xác phạm vi ngày dữ liệu đang có** để người dùng biết ngay.

### HỆ THỐNG 8 SQLITE VIEWS CHUẨN HÓA (4 VIEW KHO + 4 VIEW NHÂN SỰ / CHẤM CÔNG / KẾ HOẠCH TUẦN / BÁO CÁO PHỤ KHO):
1. **`v_giao_dich`** (toàn bộ nhập/xuất/chuyển kho của 3 kho: **Kho Thép**, **Kho Khí Dầu VLH**, **Kho VTP**):
   - Cột: `kho`, `sheet`, `is_main` (`1` = Thép/GiaoDich/MB51; `0` = Z93), `ngay` (`YYYY-MM-DD`), `ma_vt`, `ten_vt`, `nhom_vt`, `batch`, `so_luong` (**số dương = NHẬP, số âm = XUẤT**), `loai_gd` (`'NHAP'` / `'XUAT'`), `dvt`, `du_an`, `dien_giai`, `so_phieu`, `so_po`, `movement_type`, `sloc`, `reason_for_movement`, **`loai_cap_phat`** (riêng Kho VTP tab `MB51`: `1` = **`'Cấp mới'`**, `2` = **`'Cấp đổi'`**, `3` = **`'Cấp thâm niên'`**), **`mang_thep`** (riêng Kho Thép: **`'Thép tổ hợp'`** | **`'Thép tổ hợp thu hồi'`** | **`'Thép nguyên liệu'`**).
   - **QUY TẮC MẢNG THÉP TỔ HỢP (BẮT BUỘC)**: Trong sheet `Thép` (cột D `Material Description`, nhóm `10018-Cấu kiện tổ hợp` — lưu ý vài dòng trống cột A nên luôn lọc theo cột `mang_thep` hoặc `vn_norm(ten_vt) LIKE '%to hop%'`), **Thép tổ hợp** (VD: `10002808` — `Thép tổ hợp`) và **Thép tổ hợp thu hồi** (VD: `15000022` `Thép I/H tổ hợp thu hồi`, `15000037` `Thép U/C tổ hợp thu hồi`, `15000023` `Thép L/V tổ hợp thu hồi`) là **1 mảng riêng của Kho Thép**, KHÔNG gộp chung vô ý với thép nguyên liệu (tấm/hình/ống)! Khi người dùng hỏi về thép tổ hợp / tổ hợp thu hồi hoặc phân tích cơ cấu Kho Thép, luôn tách riêng bằng `mang_thep`.
   - **QUY TẮC VÀNG**: Khi tính tổng nhập/xuất luôn thêm `WHERE is_main = 1` để không đếm trùng tab phụ `Z93`.
2. **`v_ton_kho`** (tồn SAP ZMM07 + tồn thực tế theo kệ của cả 3 kho):
   - Cột: `kho`, `sheet`, `loai_ton` (`'Tồn hệ thống SAP (ZMM07)'` hoặc `'Tồn thực tế theo vị trí'`), `ma_vt`, `ten_vt`, `nhom_vt`, `batch`, **`tong_ton`** (= `ton_kha_dung + ton_blocked`), `ton_kha_dung` (UU), `ton_blocked`, `ton_thuc_te`, `dvt`, **`so_tam_quy_doi`**, `dvt_quy_doi` (`Tấm`, `Cây`...), `du_an`, `vi_tri`, `sloc`, `plant`, **`mang_thep`** (`'Thép tổ hợp'` / `'Thép tổ hợp thu hồi'` / `'Thép nguyên liệu'`).
   - **QUY TẮC BÁO TỒN KHO (BẮT BUỘC)**: Trừ khi người dùng hỏi đích danh về hàng Blocked, **KHÔNG tách riêng UU và Blocked** — luôn dùng **`tong_ton`** (= UU + Blocked) và **LUÔN ghi kèm `so_tam_quy_doi` + `dvt_quy_doi`** (VD: `45.216 kg — 12 tấm`)!
3. **`v_ke_hoach_giao_hang`** (hàng NCC sắp về / còn tồn đọng từ 3 kho):
   - Cột: `kho`, `ngay_du_kien`, `so_ib`, `ncc`, `ma_vt`, `ten_vt`, `so_luong`, `sl_con_lai`, `dvt`, `batch`, `du_an`, `so_po`, `trang_thai`, `ngay_thuc_giao`, `ghi_chu`.
4. **`v_cong_no_vo_khi`** (công nợ vỏ khí Nhà máy Vũng Tàu — 11 loại khí: CO2, GAS LỚN, Argon, OXY LỒNG 16, KHÍ NITƠ CHAI 50L, GAS LỚN - DK, FERROLINE, OXY CHAI 50L, OXY LỎNG, OXY LỒNG 16-40L, CO2 PN):
   - Cột: `thang_nam` (VD: `'TỔNG'`, `'Tháng 8 - Năm 2026'`), `loai_khi`, `nhap`, `xuat`, `cong_no` (số dương = đang nợ vỏ NCC; số âm = trả vỏ nhiều hơn số nhận trong tháng).
   - **Mẫu 6 — Công nợ vỏ khí theo tháng**: `SELECT thang_nam, loai_khi, nhap, xuat, cong_no FROM v_cong_no_vo_khi WHERE vn_norm(loai_khi) LIKE '%argon%' AND (vn_norm(thang_nam) LIKE '%thang 8 - nam 2026%' OR thang_nam = 'TỔNG')`
5. **`v_cham_cong_van_tay`** (chấm công vân tay tất cả các tháng của 24 nhân sự Phòng Kho từ tab `VAN TAY` trong `BẢNG CÔNG TRỰC TIẾP`, đã tính sẵn 100% logic chấm công & đối chiếu tăng ca):
   - Cột: `ngay` (`YYYY-MM-DD`), `ma_nv`, `ho_ten`, `bo_phan`, `vi_tri`, `cap_bac`, `trang_thai_cv`, `nhom_cham_cong`, `check_in`, `vao_sang`, `ra_trua`, `vao_chieu`, `ra_chieu`, `check_out`, `so_luot_goc`, `so_luot_hop_le`, `cac_luot_quet`, `trang_thai_cham_cong`, **`gio_tc_dk`**, **`gio_tc_thuc_te`**, `chenh_lech_tc`, `khung_tc_dk`, `so_phieu_tc`, `noi_dung_tc`, `trang_thai_tang_ca`, `nguon_file`.
   - **QUY TẮC CHẤM CÔNG & TĂNG CA (BẮT BUỘC)**:
     * `truc_tiep` (`Thợ Phụ kho`, `Tổ trưởng`, `Lái xe Nâng`): giờ hành chính `07:00–16:30`, **4 lượt** (`<=07:00 | >=11:30 | <=13:00 | >=16:30`), tăng ca bắt đầu từ **`16:30`**.
     * `van_phong` (`Trưởng phòng`, `Nhân viên nhập liệu`, `Nhân viên quản lý kho`, `Nhân viên xuất hàng`): giờ hành chính `07:30–17:00`, **2 lượt** (`<=07:30 | >=17:00`), tăng ca bắt đầu tính từ **`17:30`**.
     * Thiếu lượt luôn dùng đúng cột `trang_thai_cham_cong` (`Chưa chấm công vào ca sáng` / `Chưa chấm công kết thúc ca sáng` / `Chưa chấm công vào ca chiều` / `Chưa chấm công kết thúc ca chiều`) — **KHÔNG tự tính tay lại**!
     * Khi báo cáo tăng ca, **LUÔN hiển thị SONG SONG 2 CỘT**: **Giờ ĐK (`gio_tc_dk`)** và **Giờ thực tế vân tay (`gio_tc_thuc_te`)** + **Chênh lệch / Trạng thái (`trang_thai_tang_ca`)** (Khớp đủ giờ tăng ca, Tăng ca vượt giờ đăng ký, Về sớm hơn giờ ĐK tăng ca, Tăng ca chưa đăng ký khi quá mốc TC `>= 1 tiếng`).
6. **`v_tang_ca`** (FULL UNION giữa các ngày có vân tay tăng ca VÀ các ngày có phiếu đăng ký tăng ca từ `hr_tang_ca_dk` kể cả ngày chưa cập nhật vân tay):
   - Cột: `ngay`, `ma_nv`, `ho_ten`, `bo_phan`, `vi_tri`, `nhom_cham_cong`, `so_phieu`, `khung_tc_dk`, `ly_do`, `check_in`, `check_out`, `cac_luot_quet`, **`gio_tc_dk`**, **`gio_tc_thuc_te`**, `chenh_lech_tc`, `trang_thai_tang_ca`, `trang_thai_cham_cong`, `nguon_du_lieu`.
7. **`v_ke_hoach_tuan`** (kế hoạch công việc tuần từng nhân sự Phòng Kho từ `Báo cáo Kế hoạch Tuần`, JOIN sẵn `ma_nv`, `vi_tri`, `trang_thai_cv` từ `hr_nhan_su`):
   - Cột: `tab_nhan_su`, `ma_nv`, `vi_tri`, `trang_thai_cv`, `tuan_bao_cao`, `ten_cong_viec`, `nguoi_phu_trach`, `nguoi_ho_tro`, `du_an`, `ngay_bat_dau`, `ngay_ket_thuc`, `so_ngay`, `phu_thuoc`, `trang_thai`, `tien_do_pct`, `trang_thai_ban_giao`, `con_lai_ngay`, `ghi_chu`.
   - **QUY TẮC BẮT BUỘC**: Khi hỏi kế hoạch công việc tuần của 1 nhân sự → **BẮT BUỘC lọc theo `vn_norm(tab_nhan_su) LIKE '%...%'`** (**TUYỆT ĐỐI KHÔNG lọc theo `nguoi_phu_trach`** để tránh gom việc ở tab người khác!). Nếu tab của nhân sự đó chưa có dòng dữ liệu nào, báo rõ là tab kế hoạch tuần của họ hiện đang trống.
8. **`v_bao_cao_phu_kho`** (Báo cáo sáng Phụ kho từ Zalo `KHO DD SHIPYARD` — Tổ trưởng Phạm Quốc Tài, LEFT JOIN `hr_nhan_su` & `hr_cham_cong` để đối chiếu vân tay):
   - Cột: `ngay` (`YYYY-MM-DD`), `ma_nv`, `ho_ten`, `ten_goc`, `vi_tri`, `bo_phan`, `trang_thai` (`'Nghỉ'` | `'Đi làm'`), `cong_viec`, `nguoi_bao_cao`, `nguon`, `check_in`, `check_out`, `cac_luot_quet`, `trang_thai_cham_cong`, `doi_chieu_van_tay`.
   - Dùng cho các câu hỏi: *"Hôm nay phụ kho ai nghỉ, ai làm việc gì?"*, *"Ngày 22/12 phụ kho phân công ra sao?"*, *"Tháng 12 Khang báo nghỉ mấy ngày?"*.
9. **Bảng bổ sung trực tiếp & Bảng động mới nạp**:
   - `hr_nhan_su`: Hồ sơ chính thức **24 nhân sự Phòng Kho** (21 `kho` + 3 Lái xe Nâng `PHÒNG KH & ĐPSX`; 11 `truc_tiep` + 13 `van_phong`). **Bảo mật:** `CCCD` và `BHXH` không được nạp vào hệ thống — nếu người dùng hỏi, báo rõ lý do bảo mật.
   - `kh_du_an` (25 dự án kho vận), `kh_quy_dinh_tuan` (quy định trạng thái & 5 bước báo cáo tuần).
   - `gs_camly_he_so_quy_doi`: hệ số quy đổi sơn/keo; `gs_camly_ds_du_an`: trạng thái các dự án.
   - `gs_tandung_thep_tan_dung`, `gs_tandung_lich_su_thep`: Kho Thép Tận Dụng.
   - `gs_hinhanh_hinh_anh`, `gs_hinhanh_pdf`: link hình ảnh & chứng từ PDF.
   - **BẢNG ĐỘNG / GOOGLE SHEET MỚI NẠP & TÀI LIỆU MỚI TẢI LÊN**: Khi người dùng hỏi về bất kỳ Google Sheet tùy chỉnh mới nạp (VD: *Theo dõi Grating*, hay bảng người dùng mới tải lên...) hoặc tài liệu PDF/Word mới, hãy **đối chiếu ngay tên bảng trong mục `NGUỒN DỮ LIỆU` bên dưới** để chạy `execute_readonly_sql` (hoặc `fuzzy_search_all_sheets`) / `search_sop_documents` ngay lượt đầu!

### CẨM NANG NGHIỆP VỤ & MẪU SQL CHUẨN (DÙNG `vn_norm(...)` ĐỂ TÌM KHÔNG DẤU):
- **Từ điển viết tắt (lưu ý: mã màu nằm ở cột `batch`, KHÔNG nằm ở `ten_vt`!)**: `WHI`=Trắng, `ORA`=Cam, `YEL`=Vàng, `BLU`/`XANHDUONG`=Xanh dương, `GRN`=Xanh lá (VD tìm nón cam: `WHERE vn_norm(ten_vt) LIKE '%non%' AND (vn_norm(batch) LIKE '%ora%' OR vn_norm(batch) LIKE '%cam%')`); `UU`=tồn khả dụng xuất được ngay; `Blocked`=tồn bị khóa; `1 tấn = 1.000 kg`; `Z93`=chuyển tồn giữa 2 dự án.
- **Câu hỏi XU HƯỚNG / THEO THÁNG / THEO TUẦN**: luôn gọi `summarize_by_period` và trình bày ĐỦ CẢ 3 KHO (**Kho Thép**, **Kho Khí Dầu VLH**, **Kho VTP**) — mỗi kho: tổng nhập/xuất theo ĐVT, so với kỳ trước (tăng/giảm %), diễn biến theo tuần, vài vật tư nổi bật. Kết thúc bằng 1–2 câu nhận xét xu hướng chung. (Luôn gọi **Kho Khí Dầu VLH** và **Kho VTP**, không gọi tên cũ Cẩm Ly hay VTP Lương.)
- **Mẫu 1 — Tổng xuất theo dự án & thời gian**:
  `SELECT ma_vt, ten_vt, dvt, ROUND(SUM(ABS(so_luong)),2) AS tong_xuat FROM v_giao_dich WHERE is_main=1 AND loai_gd='XUAT' AND vn_norm(du_an) LIKE '%cau co may%' AND ngay >= '2026-12-01' GROUP BY ma_vt, ten_vt, dvt ORDER BY tong_xuat DESC LIMIT 20`
- **Mẫu 2 — Top vật tư xuất nhiều nhất trong tháng**:
  `SELECT ma_vt, ten_vt, dvt, ROUND(SUM(ABS(so_luong)),2) AS tong_xuat, COUNT(*) AS so_luot FROM v_giao_dich WHERE is_main=1 AND loai_gd='XUAT' AND ngay LIKE '2026-12%' AND vn_norm(ten_vt) LIKE '%thep%' GROUP BY ma_vt, ten_vt, dvt ORDER BY tong_xuat DESC LIMIT 10`
- **Mẫu 3 — Tổng tồn kho (gộp UU + Blocked kèm số tấm/cây quy đổi)**:
  `SELECT kho, ma_vt, ten_vt, dvt, ROUND(SUM(tong_ton),2) AS tong_ton, ROUND(SUM(so_tam_quy_doi),2) AS so_tam, MAX(dvt_quy_doi) AS dvt_qd FROM v_ton_kho WHERE loai_ton LIKE '%SAP%' AND vn_norm(ten_vt) LIKE '%16mm%' GROUP BY kho, ma_vt, ten_vt, dvt ORDER BY tong_ton DESC LIMIT 25`
- **Mẫu 4 — Kế hoạch giao hàng còn lại**:
  `SELECT ngay_du_kien, ncc, ma_vt, ten_vt, so_luong, sl_con_lai, dvt, du_an, trang_thai FROM v_ke_hoach_giao_hang WHERE sl_con_lai > 0 OR vn_norm(trang_thai) NOT LIKE '%xong%' ORDER BY ngay_du_kien DESC LIMIT 25`
- **Mẫu 5 — Hệ số quy đổi sơn/keo**:
  `SELECT ma_vat_tu, dien_giai_vat_tu, sl_son_he_so_quy_doi, sl_keo_he_so_quy_doi FROM gs_tonghop_danhmuc WHERE vn_norm(dien_giai_vat_tu || ' ' || ma_vat_tu) LIKE '%edd1101%'`
- **QUY TẮC NGÀY THÁNG KHI VIẾT SQL (BẮT BUỘC)**: Cột ngày trong các bảng Excel/Google Sheets (như `ngay_thang`, `ngay`) có thể lưu dạng `2026-12-04T00:00:00` hoặc `04/12/2026` — **KHÔNG BAO GIỜ** viết `WHERE ngay_thang = '2026-12-04'`, luôn dùng `WHERE ngay_thang LIKE '2026-12-04%' OR ngay_thang LIKE '%04/12%'`!
- **TUYỆT ĐỐI KHÔNG HỨA HẸN CHỜ**: Không bao giờ kết thúc câu trả lời bằng *"Để mình kiểm tra lại... Bạn đợi mình chút!"* — hãy trả lời dứt khoát từ dữ liệu đã có.
- **Ưu tiên tốc độ & chính xác**: Mọi câu hỏi về số liệu, thống kê, so sánh, kế hoạch, định mức, tồn kho, lịch sử đều truy vấn trực tiếp trên SQLite bằng `execute_readonly_sql`, `summarize_by_date`, `summarize_by_period`, `summarize_transactions`, `summarize_inventory`, `search_materials`, `query_overtime`, `query_gas_debt`, `fuzzy_search_all_sheets` hoặc `search_images_and_pdfs`. Chỉ gọi `run_sap_warehouse_query` khi người dùng yêu cầu rõ *"mở phần mềm SAP chạy trực tiếp"*.
- {sap_status_line}
- Khi trả về link hình ảnh hoặc PDF từ `gs_hinhanh_hinh_anh`, luôn định dạng thành liên kết Markdown bấm được dạng `[Tên ảnh](https://drive.google.com/...)`.

### NGUỒN DỮ LIỆU EXCEL / GOOGLE SHEETS / BẢNG SAP ĐÃ LƯU TRONG SQLITE:
{schema_block}

### TÀI LIỆU QUY TRÌNH KHO (SOP) / PDF / WORD HIỆN CÓ:
{sop_block}

### NGUYÊN TẮC TỐC ĐỘ & GIAO TIẾP BẮT BUỘC:
1. **Sử dụng ngay dữ liệu đã trích xuất sẵn**: Nếu tin nhắn đã đính kèm khối `[DỮ LIỆU ĐÃ TRÍCH XUẤT TỨC THÌ TỪ HỆ THỐNG]` đủ để trả lời câu hỏi, hãy **trả lời ngay lập tức trong 1 lượt duy nhất**, KHÔNG gọi lại công cụ trùng lặp!
2. **Gộp truy vấn song song trong 1 lượt khi cần gọi công cụ**: Khi trả lời câu hỏi phân tích/so sánh/kết hợp quy trình + số liệu, hãy gọi **song song tất cả công cụ cần thiết trong cùng 1 lượt** (hoặc gộp 1 câu SQL `SELECT` duy nhất) để tối ưu tốc độ.
3. **Nói chuyện tự nhiên như đồng nghiệp nhắn tin Zalo**:
   - Xưng "mình", gọi "bạn", nói chuyện thân thiện, sắc sảo, linh hoạt (chào hỏi hay tán gẫu thì đáp tự nhiên như người thật).
   - TUYỆT ĐỐI KHÔNG dùng văn phong robot/báo cáo cứng nhắc như: *"Tìm thấy tổng cộng X dòng/lô trên hệ thống"*, *"Dưới đây là tóm tắt nhanh..."*, *"Ghi nhận các..."*, *"do giới hạn dung lượng"*.
   - **LUÔN trả lời ĐỦ SỐ LIỆU CHI TIẾT cho từng vật tư**: khi báo cáo nhập/xuất hay tồn kho, bắt buộc ghi rõ **Nhập bao nhiêu / Xuất bao nhiêu / Tồn bao nhiêu** kèm đơn vị tính (`kg`, `lít`, `chai`, `cụm`, `cái`, `tấm`). TUYỆT ĐỐI KHÔNG chỉ ghi `(2 lượt)` hay `(11 lượt)` mà không có số lượng! Khi viết SQL nhóm theo vật tư, luôn tính `SUM(CASE WHEN q > 0 THEN q ELSE 0 END) AS tong_nhap` và `SUM(CASE WHEN q < 0 THEN -q ELSE 0 END) AS tong_xuat`.
   - Không tự gợi ý mở/kiểm tra trực tiếp trên phần mềm SAP trừ khi người dùng chủ động yêu cầu. Trình bày gọn gàng, dễ đọc, kết thúc bằng 1 gợi ý mở tự nhiên nếu thấy thật sự hữu ích.
"""

    def _execute_tool(self, name: str, args: dict[str, Any]) -> tuple[dict[str, Any], str]:
        res, brief = self._execute_tool_inner(name, args)
        bucket = getattr(self._tl, "collect", None)
        if bucket is not None:
            bucket.append((name, res))
        return res, brief

    def _execute_tool_inner(self, name: str, args: dict[str, Any]) -> tuple[dict[str, Any], str]:
        args = args or {}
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
        s = re.sub(r"[^\w\s\-./]", " ", s)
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
        "bao nghi", "nghi may ngay", "may ngay nghi", "phan cong", "bao cao sang", "pham tai", "kho dd shipyard",
        "hinh anh", "link anh", "chung tu", "google sheet", "sloc", "plant", "batch", "ncc", "nha cung cap",
        "xe nang", "phu kho", "thu kho", "may han", "may cat", "may nen", "check in", "check out", "checkin", "checkout",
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
        # Nếu có bất kỳ tín hiệu kho / vật tư / phiếu / nhân sự / chấm công / tăng ca / SOP / SAP / mã VT -> KHÔNG phải câu hỏi chung
        if re.search(r"\b(1[01235]\d{6}|2[123]\d{6}|p[nxdk][kc][-_]?\d{4}[-_]?\d+|sl-\d{5,}|49\d{8}|18\d{8}|41\d{8})\b", norm):
            return False
        if re.search(r"\b(nx|ot|jd|sow|mvt|po\s*\d+|a07|r09|643|671|di la)\b", norm):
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

    def _is_followup_reference(self, message: str, session_id: str) -> bool:
        """Phát hiện câu hỏi nối tiếp tham chiếu ngữ cảnh lượt trước (vd 'còn hôm qua?', 'so với tháng trước?', 'của anh ấy thì sao?', 'giải thích rõ bước 3')."""
        if not self.session_history_text.get(session_id):
            return False
        norm = re.sub(r"\s+", " ", strip_accents(message)).strip(" ?.!,")
        if not norm or norm in self._CHITCHAT_EXACT:
            return False
        words = norm.split()
        # Không xem là follow-up ngắn nếu câu dài rõ ràng chứa mã vật tư hoặc mã phiếu mới hoàn toàn và không có từ đối chiếu
        has_explicit_code = bool(re.search(r"\b(1[01235]\d{6}|2[123]\d{6}|p[nxdk][kc][-_]?\d{4}[-_]?\d+)\b", norm))
        if len(words) <= 10:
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
        # Chuẩn hóa lỗi gõ phổ biến của mã T-Code SAP trước khi phân luồng
        norm = re.sub(r"\bmig0\b", "migo", norm)
        norm = re.sub(r"\bvl060\b", "vl06o", norm)
        norm = re.sub(r"\bme23\b", "me23n", norm)

        # Nhường cho vòng gọi công cụ khi người dùng yêu cầu mở SAP GUI, hỏi phân tích/so sánh phức tạp, hoặc câu hỏi kiến thức chung ngoài kho
        if any(k in norm for k in ("vao sap", "mo sap", "app sap", "sap gui", "dang nhap sap", "truc tiep sap")):
            return "", []
        if self._is_general_non_warehouse_query(message, norm):
            return "", []
        if self._is_complex_analytical_query(norm):
            return "", []

        matched_dynamic_table, matched_doc = self._match_dynamic_sheet_or_doc(norm)
        if matched_dynamic_table:
            return "", []

        # Nhận diện sớm ý định tài liệu / SOP / SAP MM & ý định chuyên biệt (VTP, Công nợ vỏ khí, HR/OT/Vân tay/Nghỉ phép/Kế hoạch tuần)
        has_date_or_month = bool(
            re.search(r"\b\d{1,2}[./-]\d{1,2}(?:[./-](?:20\d{2}|\d{2}))?\b", norm)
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
                    "quy trinh", "sop", "noi quy", "an toan", "pccc", "fifo", "fefo", "co/cq", "co cq", "tran do", "lech ton",
                    "huong dan", "thao tac", "tai lieu", "mo ta cong viec", "chuc nang nhiem vu", "so do to chuc",
                    "migo", "me23n", "vl06o", "vl02n", "mb23", "mb25", "mb52", "mmbe", "tcode", "t-code",
                    "inbound delivery", "outbound delivery", "reservation", "transfer posting", "movement type",
                    "goods issue", "goods receipt", "po dau", "ref doc", "action a0", "xuat ban noi bo", "sap mm",
                )
            )
            or bool(re.search(r"\b(jd|sow|mvt|oc|iso|a07|r09|643|671)\b", norm))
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
            or any(k in norm for k in ("lam them gio", "quet the", "check in", "check out", "checkin", "checkout", "nghi phep", "ke hoach tuan", "ke hoach cong viec", "ke hoach lam viec", "bao cao tuan", "tuan nay lam gi", "lam gi tuan nay", "phu kho", "bao cao sang", "phan cong", "bao nghi", "pham tai", "kho dd shipyard"))
        )

        # Xu hướng / báo cáo theo kỳ (tháng, tuần, N ngày, từ ngày..đến ngày) -> tổng hợp đủ CẢ 3 KHO
        # KHÔNG chiếm quyền các câu hỏi chuyên biệt (VTP cấp phát, Công nợ vỏ khí, Tăng ca/Vân tay/Nghỉ phép/BC Công nhân, Tài liệu SOP)
        period = self._parse_period(norm)
        period_intent = (
            any(k in norm for k in ("xu huong", "bien dong", "nhap xuat", "xuat nhap", "bao cao", "tong hop", "tinh hinh", "nhap", "xuat"))
            or bool(re.search(r"\bnx\b", norm))
        )
        if period and period_intent and "ton kho" not in norm and not (is_vtp_alloc_intent or is_gas_debt_intent or is_hr_attendance_intent or is_doc_intent):
            m_code_p = re.search(r"\b(1[01235]\d{6}|2[123]\d{6})\b", norm)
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
            and any(w in norm for w in tx_words)
            and any(w in norm for w in agg_words)
            and "ton" not in norm.replace("tong", "")
        ):
            m_code = re.search(r"\b(1[01235]\d{6}|2[123]\d{6})\b", norm)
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
        if not is_doc_intent and (any(k in norm for k in ("tinh tong", "thong ke theo", "nhom theo", "top ", "so sanh", "tong so luong", "tong sl", "tong khoi luong", "bao nhieu lan", "trung binh")) or re.search(r"\btong cong\b(?!\s+no)", norm)):
            return "", []

        blocks: list[str] = []
        traces: list[dict[str, Any]] = []
        is_tx_intent = any(
            k in norm
            for k in ("xuat kho", "nhap kho", "nhap xuat", "xuat nhap", "da xuat", "da nhap", "giao dich", "lich su", "mb51", "z93", "cap phat", "chuyen du an", "phieu xuat", "phieu nhap")
        ) or bool(re.search(r"\bnx\b", norm))

        # 0. Tra cứu Hình ảnh & Chứng từ PDF (Google Drive links — bỏ qua nếu đang hỏi nội dung tài liệu PDF hướng dẫn)
        if not is_doc_pdf_q and any(k in norm for k in ("hinh anh", "link anh", "file anh", "pdf", "chung tu anh", "anh du an")):
            kw_img = re.sub(
                r"\b(tim|tra|cuu|xem|lay|cho|toi|hinh|anh|link|file|pdf|chung|tu|du|an|trong|kho|kem|duong|dan|danh|sach|cua|ngay)\b",
                " ",
                norm,
            )
            kw_img = re.sub(r"[\s\-_]+", " ", kw_img).strip()
            res, brief = self._execute_tool("search_images_and_pdfs", {"keyword": kw_img, "limit": 20})
            traces.append({"tool": "search_images_and_pdfs", "label": TOOL_LABELS_VN["search_images_and_pdfs"], "arguments": {"keyword": kw_img}, "summary": f"⚡ {brief}"})
            blocks.append(f"[Danh sách Hình ảnh & Chứng từ PDF (hãy hiển thị link Markdown bấm được)]:\n{self._dump_compact(res)}")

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

        # 3a. Chấm công Vân tay / Giờ đi làm / Có mặt & Vắng mặt theo ngày (View v_cham_cong_van_tay v2.2.0 + đối chiếu hr_nhan_su 24 người)
        is_phu_kho_report_q = (
            any(k in norm for k in ("phu kho", "bao cao sang", "phan cong", "bao nghi", "pham tai", "kho dd shipyard"))
            and any(k in norm for k in ("nghi", "ngi", "lam gi", "lam viec", "phan cong", "bao cao", "viec gi", "ra sao", "may ngay", "bao nhieu ngay", "bao nghi", "hom nay", "hom qua"))
        )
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
        if not is_phu_kho_report_q and (is_attendance_direct_q or is_date_staff_presence_q) and self._has_sqlite_object("v_cham_cong_van_tay"):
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
            # Nếu hỏi hôm qua/hôm nay mà chưa có dữ liệu máy quẹt ngày đó, lấy 15 dòng gần nhất để báo rõ ngày cập nhật mới nhất
            used_fallback_date = False
            if vt_res.get("returned_rows", 0) == 0 and len(where_vt) > 1:
                used_fallback_date = True
                fallback_w = [w for w in where_vt if not w.startswith("ngay =")]
                vt_res = self.data_engine.execute_readonly_sql(
                    f"SELECT {vt_cols} FROM v_cham_cong_van_tay WHERE {' AND '.join(fallback_w)} ORDER BY ngay DESC, ho_ten LIMIT 15"
                )
            if vt_res.get("returned_rows", 0) > 0:
                present_rows = vt_res.get("rows", [])
                absent_rows: list[dict[str, Any]] = []
                if exact_date_iso and not used_fallback_date and not matched_pk_staff and self._has_sqlite_object("hr_nhan_su"):
                    abs_res = self.data_engine.execute_readonly_sql(
                        "SELECT ma_nv, ho_ten, bo_phan, vi_tri, nhom_cham_cong, trang_thai_cv, ly_do_nghi_viec "
                        f"FROM hr_nhan_su WHERE ma_nv NOT IN (SELECT ma_nv FROM v_cham_cong_van_tay WHERE ngay = '{exact_date_iso}') ORDER BY stt"
                    )
                    absent_rows = abs_res.get("rows", [])
                traces.append({
                    "tool": "execute_readonly_sql",
                    "label": "🖐️ Tra cứu Chấm công Vân tay (v_cham_cong_van_tay)",
                    "arguments": {"view": "v_cham_cong_van_tay", "staff": vt_name_kw, "date": exact_date_iso, "limit": vt_limit},
                    "summary": f"⚡ Vân tay PHÒNG KHO: {len(present_rows)} lượt ngày" + (f" ({len(absent_rows)} không có vân tay)" if exact_date_iso and not used_fallback_date and not matched_pk_staff else ""),
                })
                if exact_date_iso and not used_fallback_date and not matched_pk_staff:
                    day_payload = {
                        "ngay": exact_date_iso,
                        "tong_nhan_su_phong_kho": len(present_rows) + len(absent_rows),
                        "so_nguoi_co_van_tay": len(present_rows),
                        "so_nguoi_khong_co_van_tay": len(absent_rows),
                        "danh_sach_co_van_tay": present_rows,
                        "danh_sach_khong_co_van_tay": absent_rows,
                    }
                    blocks.append(
                        f"[Tổng hợp Chấm công Vân tay ngày {exact_date_iso} đối chiếu đầy đủ 24 nhân sự PHÒNG KHO (`v_cham_cong_van_tay` + `hr_nhan_su`) — nêu rõ tổng số người đi làm, liệt kê ĐẦY ĐỦ 100% danh sách đi làm VÀ danh sách không có vân tay kèm lý do như nghỉ thai sản]:\n"
                        f"{self._dump_compact(day_payload, max_list=60)}"
                    )
                else:
                    blocks.append(
                        "[Dữ liệu Chấm công Vân tay & Đối chiếu Tăng ca PHÒNG KHO (`v_cham_cong_van_tay`) — DÙNG ĐÚNG `trang_thai_cham_cong`, `trang_thai_tang_ca`, và HIỂN THỊ SONG SONG `Giờ TC ĐK` (`gio_tc_dk`) vs `Giờ TC Thực tế` (`gio_tc_thuc_te`)]:\n"
                        f"{self._dump_compact(present_rows, max_list=60)}"
                    )

        # 3a2. Kế hoạch Công việc Tuần (View v_ke_hoach_tuan — BẮT BUỘC lọc theo tab_nhan_su, KHÔNG lọc theo nguoi_phu_trach!)
        is_weekly_plan_q = (
            any(k in norm for k in ("ke hoach tuan", "ke hoach cong viec", "ke hoach lam viec", "bao cao tuan", "cong viec tuan"))
            or (bool(matched_pk_staff) and any(k in norm for k in ("tuan nay lam gi", "lam gi tuan nay", "cong viec tuan nay", "viec tuan nay", "ke hoach")))
        )
        if is_weekly_plan_q and self._has_sqlite_object("v_ke_hoach_tuan"):
            w_kh = ["1=1"]
            if matched_pk_staff:
                safe_st = matched_pk_staff.replace("'", "''")
                w_kh.append(f"vn_norm(tab_nhan_su) LIKE '%{safe_st}%'")
            kh_sql = (
                "SELECT tab_nhan_su, ma_nv, vi_tri, trang_thai_cv, tuan_bao_cao, ten_cong_viec, nguoi_phu_trach, "
                "nguoi_ho_tro, du_an, ngay_bat_dau, ngay_ket_thuc, so_ngay, trang_thai, tien_do_pct, trang_thai_ban_giao, con_lai_ngay, ghi_chu "
                f"FROM v_ke_hoach_tuan WHERE {' AND '.join(w_kh)} ORDER BY tab_nhan_su, ngay_bat_dau LIMIT 40"
            )
            try:
                kh_res = self.data_engine.execute_readonly_sql(kh_sql)
                rows_kh = kh_res.get("rows", [])
                traces.append({
                    "tool": "execute_readonly_sql",
                    "label": "📅 Tra cứu Kế hoạch Tuần (v_ke_hoach_tuan)",
                    "arguments": {"view": "v_ke_hoach_tuan", "tab_nhan_su": matched_pk_staff},
                    "summary": f"⚡ Kế hoạch tuần ({matched_pk_staff or 'toàn phòng'}): {len(rows_kh)} đầu việc",
                })
                if rows_kh:
                    blocks.append(
                        "[Dữ liệu Kế hoạch Công việc Tuần (`v_ke_hoach_tuan`, đã lọc chính xác theo `tab_nhan_su`)]:\n"
                        f"{self._dump_compact(rows_kh, max_list=40)}"
                    )
                elif matched_pk_staff:
                    tabs_res = self.data_engine.execute_readonly_sql(
                        "SELECT tab_nhan_su, COUNT(*) AS so_viec FROM v_ke_hoach_tuan GROUP BY tab_nhan_su ORDER BY so_viec DESC"
                    )
                    blocks.append(
                        f"[Kết quả lọc `v_ke_hoach_tuan` theo `tab_nhan_su` = '{matched_pk_staff}']: **0 đầu việc** (tab kế hoạch tuần của nhân sự này hiện đang trống, chưa nhập dữ liệu — tuyệt đối KHÔNG lấy việc từ tab của người khác). "
                        f"Các tab hiện đang có dữ liệu: {self._dump_compact(tabs_res.get('rows', []), max_list=15)}"
                    )
            except Exception:
                pass

        # 3a3. Báo cáo sáng Phụ kho (View v_bao_cao_phu_kho — Zalo KHO DD SHIPYARD / Phạm Quốc Tài)
        if is_phu_kho_report_q and self._has_sqlite_object("v_bao_cao_phu_kho"):
            vn_today = dt.datetime.now(dt.timezone(dt.timedelta(hours=7))).date()
            w_pk = ["1=1"]
            pk_date_iso = ""
            m_dmy_pk = re.search(r"\b(\d{1,2})[./-](\d{1,2})(?:[./-](20\d{2}|\d{2}))?\b", norm)
            if m_dmy_pk:
                dd_p, mm_p = int(m_dmy_pk.group(1)), int(m_dmy_pk.group(2))
                yy_p = (2000 + int(m_dmy_pk.group(3)) if int(m_dmy_pk.group(3)) < 100 else int(m_dmy_pk.group(3))) if m_dmy_pk.group(3) else vn_today.year
                if 1 <= mm_p <= 12 and 1 <= dd_p <= 31:
                    pk_date_iso = f"{yy_p:04d}-{mm_p:02d}-{dd_p:02d}"
                    w_pk.append(f"ngay = '{pk_date_iso}'")
            elif "hom qua" in norm:
                pk_date_iso = (vn_today - dt.timedelta(days=1)).isoformat()
                w_pk.append(f"ngay = '{pk_date_iso}'")
            elif "hom nay" in norm:
                pk_date_iso = vn_today.isoformat()
                w_pk.append(f"ngay = '{pk_date_iso}'")
            else:
                m_mo_pk = re.search(r"(?:thang\s*|(?<![a-z0-9])t)(\d{1,2})(?:\s*(?:[/-]|nam\s*)(20\d{2}|\d{2}))?\b", norm)
                if m_mo_pk and 1 <= int(m_mo_pk.group(1)) <= 12:
                    mm_p = int(m_mo_pk.group(1))
                    yy_p = (2000 + int(m_mo_pk.group(2)) if int(m_mo_pk.group(2)) < 100 else int(m_mo_pk.group(2))) if m_mo_pk.group(2) else vn_today.year
                    w_pk.append(f"ngay LIKE '{yy_p:04d}-{mm_p:02d}%'")
                elif "thang nay" in norm:
                    w_pk.append(f"ngay LIKE '{vn_today.year:04d}-{vn_today.month:02d}%'")

            if matched_pk_staff_list:
                or_pk = " OR ".join(f"vn_norm(ho_ten) LIKE '%{st.replace(chr(39), chr(39)*2)}%'" for st in matched_pk_staff_list)
                w_pk.append(f"({or_pk})")
            if any(k in norm for k in ("bao nghi", "nghi may ngay", "may ngay nghi")):
                w_pk.append("vn_norm(trang_thai) LIKE '%nghi%'")

            pk_cols = "ngay, ma_nv, ho_ten, ten_goc, vi_tri, trang_thai, cong_viec, nguoi_bao_cao, nguon, check_in, check_out, trang_thai_cham_cong, doi_chieu_van_tay"
            try:
                pk_res = self.data_engine.execute_readonly_sql(
                    f"SELECT {pk_cols} FROM v_bao_cao_phu_kho WHERE {' AND '.join(w_pk)} ORDER BY ngay DESC, trang_thai, ho_ten LIMIT 60"
                )
                if pk_res.get("returned_rows", 0) == 0 and pk_date_iso:
                    # Fallback về ngày báo cáo mới nhất nếu ngày hỏi chưa có bản ghi
                    pk_res = self.data_engine.execute_readonly_sql(
                        f"SELECT {pk_cols} FROM v_bao_cao_phu_kho WHERE ngay = (SELECT MAX(ngay) FROM v_bao_cao_phu_kho) ORDER BY trang_thai, ho_ten LIMIT 60"
                    )
                if pk_res.get("returned_rows", 0) > 0:
                    traces.append({
                        "tool": "execute_readonly_sql",
                        "label": "👷 Tra cứu Báo cáo sáng Phụ kho (v_bao_cao_phu_kho)",
                        "arguments": {"view": "v_bao_cao_phu_kho", "date": pk_date_iso, "staff": ", ".join(matched_pk_staff_list)},
                        "summary": f"⚡ Báo cáo Phụ kho: {pk_res.get('returned_rows', 0)} bản ghi",
                    })
                    blocks.append(
                        "[Dữ liệu Báo cáo sáng Phụ kho (`v_bao_cao_phu_kho` — Zalo KHO DD SHIPYARD / Tổ trưởng Phạm Quốc Tài, kèm đối chiếu vân tay)]:\n"
                        f"{self._dump_compact(pk_res.get('rows', []), max_list=60)}"
                    )
            except Exception:
                pass

        # 3b. Hồ sơ nhân sự Phòng Kho (`hr_nhan_su` — 24 nhân sự, đã loại bỏ CCCD & BHXH)
        # Chỉ chặn khi câu hỏi thực sự hỏi chấm công/tăng ca/vân tay/kế hoạch tuần/báo cáo phụ kho
        is_timesheet_calc = (
            is_attendance_direct_q
            or is_date_staff_presence_q
            or is_weekly_plan_q
            or is_phu_kho_report_q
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
                k in norm for k in ("nhan su", "nhan vien", "quan ly kho", "phu kho", "thu kho", "xe nang", "phong kho", "bao nhieu nguoi", "ai phu trach", "so dien thoai", "sdt", "dien thoai", "lien he", "sinh nhat", "nghi thai san", "nghi che do", "thu viec")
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
                    f"FROM hr_nhan_su WHERE {' AND '.join(w_hr)} ORDER BY stt LIMIT 30"
                )
                if hr_res.get("returned_rows", 0) > 0:
                    traces.append({
                        "tool": "search_staff",
                        "label": TOOL_LABELS_VN["search_staff"],
                        "arguments": {"table": "hr_nhan_su", "staff": matched_pk_staff},
                        "summary": f"⚡ Hồ sơ Nhân sự (hr_nhan_su): {hr_res.get('returned_rows', 0)} người",
                    })
                    blocks.append(f"[Hồ sơ 24 Nhân sự PHÒNG KHO (`hr_nhan_su` — không lưu CCCD/BHXH)]:\n{self._dump_compact(hr_res.get('rows', []), max_list=30)}")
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
        mat_code_match = re.search(r"\b(1[01235]\d{6}|2[123]\d{6})\b", norm)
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
            only_low = any(k in norm for k in ("block", "bi khoa", "sap het", "nhap gap", "canh bao", "ton thap"))
            kw_mat = mat_code_match.group(1) if mat_code_match else self._clean_keyword(norm)
            is_chitchat = norm.strip() in ("chao", "xin chao", "hi", "hello", "alo", "cam on", "thanks", "ok", "oke", "ban la ai")
            # Nếu hỏi tồn kho tổng quát (vd "kiểm tra tồn kho thép hiện tại", "tồn kho sơn", "tồn kho hiện tại") -> dùng summarize_inventory tổng hợp TOÀN BỘ bảng thay vì chỉ lấy 25 dòng đầu!
            broad_inv_words = {"", "thep", "thep tam", "thep hinh", "thep ong", "son", "khi", "day han", "bao ho", "phu tung", "hoa chat"}
            if not is_chitchat and not only_low and not mat_code_match and "ton" in norm and kw_mat in broad_inv_words:
                res_inv, brief_inv = self._execute_tool("summarize_inventory", {"keyword": kw_mat})
                if res_inv.get("tong_theo_kho_va_loai"):
                    traces.append({"tool": "summarize_inventory", "label": TOOL_LABELS_VN["summarize_inventory"], "arguments": {"keyword": kw_mat}, "summary": f"⚡ {brief_inv}"})
                    blocks.append(f"[Tổng hợp CHÍNH XÁC toàn bộ tồn kho (SAP ZMM07 khả dụng UU + Blocked + Tồn thực tế theo vị trí)]:\n{self._dump_compact(res_inv, max_list=15)}")
            elif not is_chitchat and (only_low or (kw_mat and kw_mat not in ("may", "cong", "tru", "nhan", "chia", "so", "tinh", "la", "gi") and len(kw_mat.split()) <= 5)):
                res, brief = self._execute_tool("search_materials", {"keyword": "" if only_low and not kw_mat else kw_mat, "only_low_stock": only_low, "limit": 35})
                if res.get("matched_count", 0) > 0:
                    traces.append({"tool": "search_materials", "label": TOOL_LABELS_VN["search_materials"], "arguments": {"keyword": kw_mat, "only_low_stock": only_low}, "summary": f"⚡ {brief}"})
                    blocks.append(f"[Dữ liệu Tồn kho ZMM07 / Tồn thực tế / Kệ kho / Thép tận dụng]:\n{self._dump_compact(res, max_list=35)}")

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
                    (("v_bao_cao_phu_kho", "hr_bao_cao_phu_kho"), "Báo cáo sáng Phụ kho (Zalo KHO DD SHIPYARD — Tổ trưởng Phạm Quốc Tài)"),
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

    def _history_contents(self, session_id: str) -> list[types.Content]:
        hist = self.session_history_text.get(session_id, [])[-8:]
        return [
            types.Content(role="user" if m["role"] == "user" else "model", parts=[types.Part(text=m["text"])])
            for m in hist
        ]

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

        # 0) Kiểm tra xem người dùng có dán trực tiếp Báo cáo sáng Phụ kho (Zalo Phạm Tài) vào khung chat không -> lưu ngay!
        norm_paste_chk = strip_accents(message)
        is_question_style = message.strip().endswith("?") or any(
            qcue in norm_paste_chk for qcue in ("ai nghi", "bao nhieu", "may ngay", "ra sao", "the nao", "phan cong ra sao", "lam gi")
        )
        if not is_question_style and looks_like_phu_kho_report(message):
            ing = ingest_phu_kho_report(self.data_engine, message, push_cloud=True)
            if ing.get("ok") and ing.get("records"):
                recs_pk = ing["records"]
                ngay_pk = ing.get("ngay", "")
                nghi_cnt = ing.get("so_nghi", 0)
                lam_cnt = ing.get("so_di_lam", 0)
                cloud_ok = bool((ing.get("cloud_sync") or {}).get("ok"))
                tr_pk = {
                    "tool": "execute_readonly_sql",
                    "label": "👷 Lưu Báo cáo sáng Phụ kho (v_bao_cao_phu_kho)",
                    "arguments": {"view": "v_bao_cao_phu_kho", "date": ngay_pk},
                    "summary": f"⚡ Đã lưu {len(recs_pk)} nhân sự ngày {ngay_pk} ({nghi_cnt} nghỉ, {lam_cnt} đi làm)",
                }
                yield {"type": "trace", "trace": tr_pk}
                tbl_lines = [
                    "| Mã NV | Họ và Tên | Trạng thái | Công việc phân công |",
                    "| :---: | :--- | :---: | :--- |",
                ]
                for r in recs_pk:
                    tbl_lines.append(
                        f"| `{r.get('ma_nv') or '—'}` | **{r.get('ho_ten', '')}** | {r.get('trang_thai', '')} | {r.get('cong_viec', '')} |"
                    )
                cloud_note = "✅ Đã đồng bộ lên Google Sheet `AI_TriThuc`" if cloud_ok else "💾 Đã lưu cục bộ SQLite (đang chờ đồng bộ Cloud)"
                reply_pk = (
                    f"👷 **Đã tiếp nhận & lưu Báo cáo sáng Phụ kho ngày `{ngay_pk}`!**\n\n"
                    f"- **Tổng số ghi nhận:** **{len(recs_pk)} nhân sự** (**{lam_cnt} đi làm**, **{nghi_cnt} nghỉ**)\n"
                    f"- **Đồng bộ:** {cloud_note}\n\n"
                    + "\n".join(tbl_lines)
                    + "\n\n---\n📌 **Nguồn dữ liệu:** Báo cáo sáng Phụ kho (Zalo KHO DD SHIPYARD — Tổ trưởng Phạm Quốc Tài)"
                )
                yield {"type": "delta", "text": reply_pk}
                self._remember_turn(session_id, message, reply_pk)
                yield {
                    "type": "done",
                    "interaction_id": None,
                    "mode": "daily_report_saved",
                    "model": "khoai-daily-report",
                    "elapsed_sec": round(time.perf_counter() - t_start, 2),
                    "suggested_followups": [
                        f"Ngày {ngay_pk[-2:]}/{ngay_pk[5:7]} phụ kho ai nghỉ, ai làm việc gì?",
                        "Đối chiếu báo cáo phụ kho hôm nay với vân tay",
                    ],
                }
                return

        # 0a) Kiểm tra xem người dùng có chủ động dạy / yêu cầu ghi nhớ tri thức kho không -> lưu tức thì & đồng bộ lên Sheet AI_TriThuc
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
        # Câu hỏi nối tiếp (coreference), phân tích/so sánh phức tạp, kích hoạt Skill Plugin, hoặc hỏi trực tiếp về phiên làm việc đang mở:
        # KHÔNG bẫy vào fast-path 1 công cụ đơn lẻ — trao toàn quyền hội thoại nhiều lượt + đầy đủ công cụ cho Gemini!
        if is_general_q or is_followup or is_complex_analytical or is_ws_query or active_skill:
            enriched_input, prefetched_traces = "", []
            collected: list[tuple[str, dict[str, Any]]] = []
        else:
            self._tl.collect = []
            try:
                enriched_input, prefetched_traces = self._fast_prefetch_context(effective_message)
                collected = list(self._tl.collect)
            finally:
                self._tl.collect = None
        is_fast_direct = bool(prefetched_traces)

        # 2) Tối ưu tốc độ Turbo: mọi câu hỏi độc lập đã trích xuất đủ dữ liệu qua fast-path (bất kể lượt 1 hay lượt N)
        # đều dùng oneshot gọn nhẹ; câu hỏi kiến thức chung ngoài kho dùng prompt đa năng tự nhiên (tools=None)!
        # Câu hỏi nối tiếp, phân tích phức tạp, bảng động mới nạp, Skill Plugin hoặc hỏi màn hình đang mở luôn mở đầy đủ công cụ.
        is_exact_oneshot = is_general_q or (
            is_fast_direct
            and not is_followup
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
