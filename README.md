# 🏭 KhoAI Assistant — AI Chatbot Toàn Diện Cho Bộ Phận Kho

Ứng dụng Web App nội bộ (tối ưu cho cả **máy tính văn phòng kho** và **điện thoại di động tại hiện trường**) kết hợp **FastAPI + Gemini 4 Interactions API + Bộ đồng bộ Excel / Google Sheets & Tài liệu Quy trình SOP**.

## ✨ Tính năng nổi bật

1. **Tra cứu toàn diện mọi thông tin kho bằng tiếng Việt tự nhiên (có dấu hoặc không dấu)**:
   - **Vật tư & Tồn kho**: Tra cứu mã VT, vị trí kệ, khu vực, số lô (`LOT`), hạn sử dụng, cảnh báo vật tư dưới tồn tối thiểu hoặc cận date (`FEFO`).
   - **Số lượng phiếu & Truy xuất phiếu**: Thống kê số lượng và giá trị phiếu Nhập (`PNK`), Xuất (`PXK`), Điều chuyển (`PDC`), Kiểm kê (`PKK`); truy xuất chi tiết từng mặt hàng bên trong phiếu hoặc tra lịch sử phiếu của một vật tư.
   - **Thông tin Nhân sự Kho**: Tra cứu thủ kho, nhân viên soạn hàng, lái xe nâng, QC kiểm hàng, lịch ca trực hôm nay, khu vực phụ trách, chứng chỉ an toàn và số điện thoại / số nội bộ (`Ext`).
   - **Quy trình Vận hành Chuẩn (SOP)**: Hỏi đáp quy trình nhập xuất `FIFO/FEFO`, xử lý hàng thiếu `CO/CQ`, thẩm quyền duyệt phiếu, kiểm kê lệch tồn, nội quy PCCC & tràn đổ hóa chất.
2. **Kết nối trực tiếp Excel & Google Sheets hiện có**:
   - Kéo-thả bất kỳ file `.xlsx` hoặc `.csv` nhiều Sheet lên giao diện Web — hệ thống tự động nhận diện dòng tiêu đề, kiểu số (kể cả dấu phẩy/dấu chấm), ngày tháng và giữ mã văn bản có số 0 ở đầu khi nạp vào SQLite.
   - Đồng bộ trực tiếp qua đường dẫn **Google Sheets** (hỗ trợ tự động đồng bộ định kỳ mỗi 5–60 phút).
3. **Minh bạch nguồn số liệu & Hỗ trợ giọng nói**:
   - Hiển thị rõ các bảng dữ liệu / quy trình AI vừa truy vấn ở mỗi câu trả lời.
   - Tích hợp nút nhập giọng nói tiếng Việt (`🎤`) tiện lợi cho nhân viên kho đang kiểm hàng trên điện thoại.
   - Có sẵn **Chế độ Tra cứu Cục bộ Nhanh** hoạt động ngay cả khi chưa nhập `GEMINI_API_KEY`.

## 🖥️ Chế độ Ứng dụng Máy tính (Tự chạy khi mở máy + Bong bóng Chat nổi)

Ứng dụng hỗ trợ chạy ngầm không hiện cửa sổ đen (qua `pythonw.exe`), tự động khởi động cùng Windows và hiển thị **Bong bóng Chat nổi (Floating Chat Bubble)** luôn nằm gọn ở góc màn hình máy tính:

- **Cài đặt tự động chạy & hiện bong bóng ngay (1 cú nhấp chuột):** Nhấp đúp vào [`Cai_Dat_Ung_Dung.bat`](./Cai_Dat_Ung_Dung.bat).
  - Tự động đăng ký khởi động cùng Windows (`HKCU\Software\Microsoft\Windows\CurrentVersion\Run` — không đòi quyền Admin).
  - Tạo biểu tượng **KhoAI - Trợ Lý Kho** trên **Màn hình Desktop** và **Start Menu**.
  - Khởi động ngầm máy chủ dữ liệu kho (điện thoại nhân viên kho cùng mạng Wi-Fi vẫn truy cập được qua `http://<IP-Máy>:8000`).
- **Thao tác với Bong bóng Chat:**
  - **Nhấp chuột trái vào bong bóng** (hoặc nhấn tổ hợp phím **`Ctrl + Shift + K`** từ bất kỳ phần mềm nào như Excel, Word, ERP): Mở / thu gọn cửa sổ Chat nhanh ngay trên màn hình.
  - **Giữ chuột trái & kéo:** Di chuyển bong bóng tới bất kỳ vị trí nào thuận tiện trên màn hình (tự nhớ vị trí cho lần mở máy sau).
  - **Huy hiệu số đỏ trên bong bóng:** Tự động đếm số lượng vật tư đang dưới mức tồn tối thiểu cần chú ý.
  - **Nhấp chuột phải vào bong bóng** (hoặc biểu tượng ở **Khay hệ thống góc đồng hồ Windows**): Mở giao diện quản lý bảng Excel/Google Sheets toàn màn hình (`🗖 Mở rộng`), cài đặt Gemini API Key, bật/tắt tự khởi động cùng Windows, ẩn bong bóng tạm thời hoặc thoát ứng dụng.
- **Gỡ tự khởi động:** Nhấp đúp vào [`Go_Cai_Dat.bat`](./Go_Cai_Dat.bat).

## 🚀 Cách chạy Web Server thủ công (Tùy chọn)

### Cách 1: Chạy nhanh bằng 1 cú nhấp chuột (Windows)
Nhấp đúp vào file [`run.bat`](./run.bat) để khởi động máy chủ tại địa chỉ:
- Trên máy chủ: `http://localhost:8000`
- Trên điện thoại nhân viên kho (cùng mạng Wi-Fi / LAN nội bộ): `http://<IP-Máy-Tính>:8000`

### Cách 2: Chạy qua dòng lệnh
```powershell
cd C:\Users\kietda\.gemini\antigravity\scratch\warehouse-ai-chatbot
.venv\Scripts\python.exe -m uvicorn app.main:app --host 0.0.0.0 --port 8000 --reload
```

## 🔑 Cấu hình Gemini API Key
- Bấm nút **⚙️ Cấu hình Gemini AI** ngay trên góc trái giao diện Web để dán `GEMINI_API_KEY` (lấy tại https://aistudio.google.com/apikey) và chọn mô hình (`gemini-4-hydrogen`, `gemini-4-argon`, `gemini-4-carbon`, hoặc `gemini-3.5-flash-lite`), **hoặc** tạo file `.env` dựa trên `.env.example`.
