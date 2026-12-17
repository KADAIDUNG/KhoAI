from __future__ import annotations

import datetime as dt
import socket
from pathlib import Path
from typing import Any

SHARED_KHO_ROOT = Path(r"\\172.18.100.60\working ddcvt\04-KHO")
SHARED_KHOAI_DIR = SHARED_KHO_ROOT / "KhoAI"
SHARED_DROP_DATA_DIR = SHARED_KHOAI_DIR / "DATA_BO_SUNG"
SHARED_ISO_DIR = SHARED_KHO_ROOT / "HỒ SƠ ISO"


def get_host_lan_ip() -> str:
    """Lấy địa chỉ IP mạng nội bộ LAN (ưu tiên dải 172.18.x.x hướng về máy chủ 172.18.100.60)."""
    for target in (("172.18.100.60", 445), ("8.8.8.8", 80)):
        sock = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        try:
            sock.connect(target)
            ip = sock.getsockname()[0]
            if ip and not ip.startswith("127."):
                return ip
        except OSError:
            continue
        finally:
            sock.close()
    try:
        return socket.gethostbyname(socket.gethostname())
    except Exception:
        return "127.0.0.1"


def publish_lan_server_info(port: int = 8000) -> dict[str, Any]:
    """Tạo thư mục 04-KHO\\KhoAI và tự động cập nhật địa chỉ Máy chủ LAN + file mở nhanh 1-click cho cả Phòng Kho."""
    lan_ip = get_host_lan_ip()
    lan_url = f"http://{lan_ip}:{port}"
    result: dict[str, Any] = {
        "lan_ip": lan_ip,
        "lan_url": lan_url,
        "shared_dir": str(SHARED_KHOAI_DIR),
        "drop_data_dir": str(SHARED_DROP_DATA_DIR),
        "published": False,
    }
    if not SHARED_KHO_ROOT.exists():
        result["note"] = "Chưa kết nối tới ổ mạng 172.18.100.60."
        return result

    try:
        SHARED_KHOAI_DIR.mkdir(parents=True, exist_ok=True)
        SHARED_DROP_DATA_DIR.mkdir(parents=True, exist_ok=True)

        # 1. File địa chỉ Máy chủ tự cập nhật (các máy khác luôn đọc file này nên không sợ đổi IP DHCP)
        (SHARED_KHOAI_DIR / "server_url.txt").write_text(lan_url + "\n", encoding="utf-8")

        # 2. File mở nhanh 1-click cho toàn bộ nhân sự PHÒNG KHO (không cần cài Python hay API Key)
        bat_content = """@echo off
chcp 65001 >nul
setlocal
set "URL_FILE=%~dp0server_url.txt"
if not exist "%URL_FILE%" (
    echo [KhoAI] Khong tim thay file server_url.txt. Vui long kiem tra May chu KhoAI dang bat.
    pause
    exit /b 1
)
set /p KHOAI_URL=<"%URL_FILE%"
set "KHOAI_URL=%KHOAI_URL: =%"

set "CHROME=%ProgramFiles%\\Google\\Chrome\\Application\\chrome.exe"
set "CHROME86=%ProgramFiles(x86)%\\Google\\Chrome\\Application\\chrome.exe"
set "CHROME_LOCAL=%LOCALAPPDATA%\\Google\\Chrome\\Application\\chrome.exe"
set "EDGE64=%ProgramFiles(x86)%\\Microsoft\\Edge\\Application\\msedge.exe"
set "EDGE=%ProgramFiles%\\Microsoft\\Edge\\Application\\msedge.exe"

if exist "%CHROME%" (
    start "" "%CHROME%" --app="%KHOAI_URL%" --window-position=180,80 --window-size=1240,820
) else if exist "%CHROME86%" (
    start "" "%CHROME86%" --app="%KHOAI_URL%" --window-position=180,80 --window-size=1240,820
) else if exist "%CHROME_LOCAL%" (
    start "" "%CHROME_LOCAL%" --app="%KHOAI_URL%" --window-position=180,80 --window-size=1240,820
) else if exist "%EDGE64%" (
    start "" "%EDGE64%" --app="%KHOAI_URL%" --window-position=180,80 --window-size=1240,820
) else if exist "%EDGE%" (
    start "" "%EDGE%" --app="%KHOAI_URL%" --window-position=180,80 --window-size=1240,820
) else (
    start "" "%KHOAI_URL%"
)
endlocal
"""
        (SHARED_KHOAI_DIR / "Mo_KhoAI_App.bat").write_text(bat_content, encoding="utf-8")

        # 3. Hướng dẫn ngắn gọn cho cả phòng
        now_str = dt.datetime.now().strftime("%d/%m/%Y %H:%M")
        guide = f"""=== KHOAI — TRỢ LÝ AI PHÒNG KHO (CHẠY QUA MẠNG NỘI BỘ LAN) ===

1. CÁCH MỞ CHO TOÀN BỘ NHÂN SỰ PHÒNG KHO (KHÔNG CẦN CÀI ĐẶT):
   - Nhấp đúp file: Mo_KhoAI_App.bat
   - Hoặc mở trình duyệt web (Edge / Chrome / điện thoại nối Wi-Fi nội bộ) truy cập:
     {lan_url}

2. THÊM FILE EXCEL / GOOGLE SHEETS TẢI VỀ:
   - Thả bất kỳ file .xlsx hoặc .csv nào vào thư mục:
     DATA_BO_SUNG
   - Máy chủ KhoAI sẽ tự động đọc (chế độ Zero-Lock không khóa file) và cập nhật cho AI trong vòng 60 giây!

Cập nhật địa chỉ máy chủ lần cuối: {now_str}
"""
        (SHARED_KHOAI_DIR / "HUONG_DAN_PHONG_KHO.txt").write_text(guide, encoding="utf-8")
        result["published"] = True
    except Exception as exc:
        result["error"] = str(exc)
    return result
