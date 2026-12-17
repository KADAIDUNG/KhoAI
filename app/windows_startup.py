from __future__ import annotations

import base64
import ctypes
import os
import subprocess
import sys
import winreg
from pathlib import Path

from app.config import BASE_DIR
from app.desktop_icon import ensure_app_ico

APP_REG_NAME = "KhoAI_Warehouse_Assistant"
RUN_KEY_PATH = r"Software\Microsoft\Windows\CurrentVersion\Run"
SHORTCUT_NAME = "KhoAI - Trợ Lý Kho.lnk"

CSIDL_PROGRAMS = 0x0002
CSIDL_DESKTOPDIRECTORY = 0x0010


def _get_special_folder(csidl: int) -> Path | None:
    buf = ctypes.create_unicode_buffer(260)
    res = ctypes.windll.shell32.SHGetFolderPathW(None, csidl, None, 0, buf)
    if res == 0 and buf.value:
        p = Path(buf.value)
        if p.exists():
            return p
    return None


def get_pythonw_executable() -> Path:
    venv_pythonw = BASE_DIR / ".venv" / "Scripts" / "pythonw.exe"
    if venv_pythonw.exists():
        return venv_pythonw
    exe = Path(sys.executable)
    pw = exe.with_name("pythonw.exe")
    return pw if pw.exists() else exe


def get_launcher_script() -> Path:
    return BASE_DIR / "run_desktop.pyw"


def get_startup_command() -> str:
    if getattr(sys, "frozen", False):
        return f'"{Path(sys.executable).resolve()}"'
    pythonw = get_pythonw_executable()
    script = get_launcher_script()
    return f'"{pythonw}" "{script}"'


def is_autostart_enabled() -> bool:
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, RUN_KEY_PATH, 0, winreg.KEY_READ) as key:
            val, _ = winreg.QueryValueEx(key, APP_REG_NAME)
            target = str(Path(sys.executable).resolve()) if getattr(sys, "frozen", False) else str(get_launcher_script())
            return bool(val and target.lower() in str(val).lower())
    except FileNotFoundError:
        return False
    except OSError:
        return False


def set_autostart(enable: bool = True) -> bool:
    """Đăng ký hoặc gỡ tự khởi động cùng Windows trong HKCU\\...\\Run (không cần quyền Admin)."""
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, RUN_KEY_PATH, 0, winreg.KEY_SET_VALUE) as key:
            if enable:
                winreg.SetValueEx(key, APP_REG_NAME, 0, winreg.REG_SZ, get_startup_command())
            else:
                try:
                    winreg.DeleteValue(key, APP_REG_NAME)
                except FileNotFoundError:
                    pass
        return True
    except OSError:
        return False


def _create_windows_shortcut(shortcut_path: Path, target_exe: Path, arguments: str, working_dir: Path, icon_path: Path) -> bool:
    # WScript.Shell COM dùng bảng mã ANSI cũ nên không nhận trực tiếp ký tự tiếng Việt 'ợ' trong tên file .lnk;
    # Tạo file tạm ASCII rồi đổi tên bằng Unicode API của Python để giữ nguyên tên tiếng Việt có dấu đẹp mắt.
    temp_lnk = shortcut_path.parent / "KhoAI_Temp_Shortcut.lnk"
    ps_script = (
        "$WshShell = New-Object -ComObject WScript.Shell\n"
        f"$Shortcut = $WshShell.CreateShortcut(\"{temp_lnk}\")\n"
        f"$Shortcut.TargetPath = \"{target_exe}\"\n"
        f"$Shortcut.Arguments = '{arguments}'\n"
        f"$Shortcut.WorkingDirectory = \"{working_dir}\"\n"
        f"$Shortcut.IconLocation = \"{icon_path},0\"\n"
        "$Shortcut.Description = \"KhoAI Assistant - Tro ly AI Bo phan Kho\"\n"
        "$Shortcut.Save()\n"
    )
    encoded = base64.b64encode(ps_script.encode("utf-16-le")).decode("ascii")
    res = subprocess.run(
        ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-EncodedCommand", encoded],
        capture_output=True,
        text=True,
    )
    if res.returncode == 0 and temp_lnk.exists():
        temp_lnk.replace(shortcut_path)
        return shortcut_path.exists()
    return False


def create_desktop_and_startmenu_shortcuts() -> dict[str, str]:
    ico = ensure_app_ico()
    if getattr(sys, "frozen", False):
        target_exe = Path(sys.executable).resolve()
        args = ""
    else:
        target_exe = get_pythonw_executable()
        args = f'"{get_launcher_script()}"'

    created: dict[str, str] = {}

    desktop_dir = _get_special_folder(CSIDL_DESKTOPDIRECTORY) or (Path(os.path.expanduser("~")) / "Desktop")
    if desktop_dir and desktop_dir.exists():
        desk_lnk = desktop_dir / SHORTCUT_NAME
        if _create_windows_shortcut(desk_lnk, target_exe, args, BASE_DIR, ico):
            created["desktop"] = str(desk_lnk)

    appdata = os.getenv("APPDATA")
    start_menu_dir = _get_special_folder(CSIDL_PROGRAMS) or (
        (Path(appdata) / "Microsoft" / "Windows" / "Start Menu" / "Programs") if appdata else None
    )
    if start_menu_dir and start_menu_dir.exists():
        sm_lnk = start_menu_dir / SHORTCUT_NAME
        if _create_windows_shortcut(sm_lnk, target_exe, args, BASE_DIR, ico):
            created["start_menu"] = str(sm_lnk)

    return created


def remove_shortcuts() -> list[str]:
    removed: list[str] = []
    appdata = os.getenv("APPDATA")
    folders = [
        _get_special_folder(CSIDL_DESKTOPDIRECTORY) or (Path(os.path.expanduser("~")) / "Desktop"),
        _get_special_folder(CSIDL_PROGRAMS)
        or ((Path(appdata) / "Microsoft" / "Windows" / "Start Menu" / "Programs") if appdata else None),
    ]
    for folder in folders:
        if folder and folder.exists():
            lnk = folder / SHORTCUT_NAME
            if lnk.exists():
                lnk.unlink(missing_ok=True)
                removed.append(str(lnk))
    return removed
