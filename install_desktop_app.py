from __future__ import annotations

import argparse
import subprocess
import sys
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent
if str(BASE_DIR) not in sys.path:
    sys.path.insert(0, str(BASE_DIR))

from app.desktop_icon import ensure_app_ico  # noqa: E402
from app.windows_startup import (  # noqa: E402
    create_desktop_and_startmenu_shortcuts,
    get_launcher_script,
    get_pythonw_executable,
    get_startup_command,
    is_autostart_enabled,
    remove_shortcuts,
    set_autostart,
)


def launch_detached() -> int:
    pythonw = get_pythonw_executable()
    script = get_launcher_script()
    DETACHED_PROCESS = 0x00000008
    CREATE_NEW_PROCESS_GROUP = 0x00000200
    proc = subprocess.Popen(
        [str(pythonw), str(script)],
        cwd=str(BASE_DIR),
        creationflags=DETACHED_PROCESS | CREATE_NEW_PROCESS_GROUP,
        close_fds=True,
    )
    return proc.pid


def main() -> None:
    parser = argparse.ArgumentParser(description="Trình cài đặt Ứng dụng Bong bóng Chat KhoAI cho Windows")
    parser.add_argument("--install", action="store_true", help="Đăng ký tự chạy cùng Windows + tạo Shortcut Desktop")
    parser.add_argument("--uninstall", action="store_true", help="Gỡ đăng ký tự chạy và xóa Shortcut")
    parser.add_argument("--launch", action="store_true", help="Khởi chạy ngay bong bóng chat trên màn hình")
    parser.add_argument("--status", action="store_true", help="Kiểm tra trạng thái cài đặt")
    args = parser.parse_args()

    if args.uninstall:
        ok = set_autostart(False)
        removed = remove_shortcuts()
        print(f"[GỠ CÀI ĐẶT] Đã tắt tự khởi động cùng Windows: {ok}")
        for p in removed:
            print(f"[GỠ CÀI ĐẶT] Đã xóa shortcut: {p}")
        return

    if args.install:
        ico = ensure_app_ico()
        print(f"[ICON] Đã tạo biểu tượng ứng dụng: {ico}")
        ok = set_autostart(True)
        print(f"[KHỞI ĐỘNG CÙNG WINDOWS] Đã đăng ký Registry HKCU\\...\\Run: {ok}")
        print(f"[LỆNH TỰ CHẠY] {get_startup_command()}")
        shortcuts = create_desktop_and_startmenu_shortcuts()
        for kind, path_str in shortcuts.items():
            print(f"[SHORTCUT {kind.upper()}] {path_str}")

    if args.launch:
        pid = launch_detached()
        print(f"[ĐÃ KHỞI CHẠY] Bong bóng Chat KhoAI đang chạy ngầm trên màn hình (PID: {pid}).")

    if args.status or (not args.install and not args.uninstall and not args.launch):
        print(f"Tự động chạy khi mở máy (Windows Startup): {'ĐANG BẬT' if is_autostart_enabled() else 'ĐANG TẮT'}")
        print(f"Lệnh khởi chạy: {get_startup_command()}")


if __name__ == "__main__":
    main()
