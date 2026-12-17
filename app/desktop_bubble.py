from __future__ import annotations

import ctypes
from ctypes import wintypes
import json
import os
import re
import socket
import subprocess
import sys
import threading
import time
import tkinter as tk
from tkinter import messagebox
import webbrowser
from pathlib import Path
from typing import Any

import httpx
from PIL import ImageTk
import pystray
import uvicorn

from app.auto_updater import check_for_update, stage_and_launch_updater
from app.config import APP_VERSION, BASE_DIR, DATA_DIR, EXCEL_DIR, ensure_directories, get_settings, update_settings
from app.desktop_icon import TRANSPARENT_KEY, build_bubble_frame, build_header_avatar, build_tray_image, ensure_app_ico
from app.sap_connector import load_sap_config, save_sap_config
from app.windows_startup import is_autostart_enabled, set_autostart

BUBBLE_POS_FILE = DATA_DIR / "bubble_position.json"
LOG_FILE = DATA_DIR / "desktop_app.log"
IPC_UDP_PORT = 18765
BUBBLE_SIZE = 74
POPUP_W = 485
POPUP_H = 580

# Win32 Constants cho Hotkey toàn cục (Ctrl + Shift + K) & Vùng làm việc màn hình
MOD_CONTROL = 0x0002
MOD_SHIFT = 0x0004
VK_K = 0x4B
WM_HOTKEY = 0x0312
HOTKEY_ID = 9001
SPI_GETWORKAREA = 0x0030


def _setup_background_stdio() -> None:
    """Khi chạy bằng pythonw.exe (không có cửa sổ console), chuyển hướng stdout/stderr vào file log."""
    ensure_directories()
    if sys.stdout is None or sys.stderr is None:
        log_handle = open(LOG_FILE, "a", encoding="utf-8", buffering=1)
        if sys.stdout is None:
            sys.stdout = log_handle
        if sys.stderr is None:
            sys.stderr = log_handle


def _enable_high_dpi() -> None:
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass


def get_work_area() -> tuple[int, int, int, int]:
    """Lấy tọa độ vùng màn hình khả dụng (trừ thanh Taskbar của Windows)."""
    rect = wintypes.RECT()
    if ctypes.windll.user32.SystemParametersInfoW(SPI_GETWORKAREA, 0, ctypes.byref(rect), 0):
        return rect.left, rect.top, rect.right, rect.bottom
    return 0, 0, 1920, 1030


def _find_or_pick_server_port(preferred: int = 8000) -> tuple[int, bool]:
    """Trả về (port, already_running_khoai)."""
    try:
        r = httpx.get(f"http://127.0.0.1:{preferred}/api/health", timeout=1.2)
        if r.status_code == 200 and "has_api_key" in r.json():
            return preferred, True
    except Exception:
        pass

    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        if s.connect_ex(("127.0.0.1", preferred)) != 0:
            return preferred, False

    for p in range(8001, 8020):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            if s.connect_ex(("127.0.0.1", p)) != 0:
                return p, False
    return preferred, False


BROWSER_CANDIDATES = [
    Path(r"C:\Program Files\Google\Chrome\Application\chrome.exe"),
    Path(r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe"),
    Path(os.path.expandvars(r"%LOCALAPPDATA%\Google\Chrome\Application\chrome.exe")),
    Path(r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"),
    Path(r"C:\Program Files\Microsoft\Edge\Application\msedge.exe"),
]
MINI_TITLE = "KhoAI Mini"
MINI_W, MINI_H = 420, 680


def find_browser_exe() -> Path | None:
    for p in BROWSER_CANDIDATES:
        if p.exists():
            return p
    return None


FULL_TITLE_PREFIX = "KhoAI —"


def _focus_window_by_prefix(prefix: str) -> int | None:
    try:
        import win32con
        import win32gui

        found: list[int] = []

        def _cb(h, _):
            try:
                if win32gui.IsWindowVisible(h) and win32gui.GetWindowText(h).strip().startswith(prefix):
                    found.append(h)
            except Exception:
                pass
            return True

        win32gui.EnumWindows(_cb, None)
        if not found:
            return None
        hwnd = found[0]
        if win32gui.IsIconic(hwnd):
            win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)
        else:
            win32gui.ShowWindow(hwnd, win32con.SW_SHOW)

        # Kiểm tra nếu cửa sổ bị văng ra ngoài màn hình (VD: -32000, -32000) thì kéo ngay về giữa màn hình chính
        wl, wt, wr, wb = get_work_area()
        l, t, r, b = win32gui.GetWindowRect(hwnd)
        is_offscreen = (l < wl - 80) or (t < wt - 80) or (l > wr - 120) or (t > wb - 100) or (r - l < 250) or (b - t < 200)
        if is_offscreen:
            win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)
            w = min(1240, max(900, wr - wl - 80))
            h = min(820, max(620, wb - wt - 60))
            nx = wl + (wr - wl - w) // 2
            ny = wt + (wb - wt - h) // 2
            win32gui.SetWindowPos(hwnd, win32con.HWND_TOPMOST, nx, ny, w, h, win32con.SWP_SHOWWINDOW)
            win32gui.SetWindowPos(hwnd, win32con.HWND_NOTOPMOST, nx, ny, w, h, win32con.SWP_SHOWWINDOW)
        else:
            # Mẹo vượt chặn SetForegroundWindow của Windows: đẩy lên TOPMOST rồi hạ về NOTOPMOST ngay lập tức
            flags = win32con.SWP_NOMOVE | win32con.SWP_NOSIZE | win32con.SWP_SHOWWINDOW
            win32gui.SetWindowPos(hwnd, win32con.HWND_TOPMOST, 0, 0, 0, 0, flags)
            win32gui.SetWindowPos(hwnd, win32con.HWND_NOTOPMOST, 0, 0, 0, 0, flags)
        try:
            win32gui.SetForegroundWindow(hwnd)
        except Exception:
            pass
        return hwnd
    except Exception:
        return None


def hide_mini_window() -> None:
    try:
        import win32con
        import win32gui

        def _cb(h, _):
            try:
                if win32gui.IsWindowVisible(h) and win32gui.GetWindowText(h).strip().startswith(MINI_TITLE):
                    win32gui.ShowWindow(h, win32con.SW_HIDE)
            except Exception:
                pass
            return True

        win32gui.EnumWindows(_cb, None)
    except Exception:
        pass


def open_app_window(url: str) -> None:
    """Mở giao diện Web App KhoAI toàn màn hình (Edge/Chrome --app) và đưa ngay lên trước mọi cửa sổ."""
    if not url.endswith("/"):
        url = url + "/"

    # Nếu cửa sổ KhoAI toàn màn hình đã mở sẵn -> đưa ngay lên trước
    if _focus_window_by_prefix(FULL_TITLE_PREFIX):
        return

    for browser_exe in BROWSER_CANDIDATES:
        if browser_exe.exists():
            try:
                subprocess.Popen(
                    [
                        str(browser_exe),
                        "--new-window",
                        f"--app={url}",
                        "--window-position=180,80",
                        "--window-size=1240,820",
                        "--disable-features=Translate,msEdgeTranslate",
                    ],
                    creationflags=subprocess.DETACHED_PROCESS | subprocess.CREATE_NEW_PROCESS_GROUP,
                )

                def _bring_to_front():
                    for _ in range(30):
                        time.sleep(0.2)
                        if _focus_window_by_prefix(FULL_TITLE_PREFIX):
                            return

                threading.Thread(target=_bring_to_front, daemon=True).start()
                return
            except Exception:
                continue
    webbrowser.open(url)


class KhoAIDesktopApp:
    """Ứng dụng Bong bóng Chat nổi trên màn hình Windows + Cửa sổ Chat nhanh + Khay hệ thống."""

    def __init__(self, server_port: int) -> None:
        self.port = server_port
        self.base_url = f"http://127.0.0.1:{self.port}"
        self.session_id = f"desktop_{int(time.time())}"
        self.badge_count = 0
        self.has_api_key = False
        self.active_model = "gemini-4-hydrogen"
        self.is_hover = False
        self.is_thinking = False
        self.is_popup_open = False
        self.is_bubble_hidden = False
        self._closing = False

        # Kéo thả bong bóng
        self._drag_start_root_x = 0
        self._drag_start_root_y = 0
        self._win_start_x = 0
        self._win_start_y = 0
        self._moved_during_drag = False

        # Kéo thả cửa sổ popup
        self._p_drag_x = 0
        self._p_drag_y = 0

        self.root = tk.Tk()
        self.root.title("KhoAI Bubble")
        self.root.overrideredirect(True)
        self.root.attributes("-topmost", True)
        self.root.configure(bg=TRANSPARENT_KEY)
        self.root.wm_attributes("-transparentcolor", TRANSPARENT_KEY)

        ico_path = ensure_app_ico()
        try:
            self.root.iconbitmap(str(ico_path))
        except Exception:
            pass

        bx, by = self._load_initial_position()
        self.root.geometry(f"{BUBBLE_SIZE}x{BUBBLE_SIZE}+{bx}+{by}")

        self.canvas = tk.Canvas(
            self.root,
            width=BUBBLE_SIZE,
            height=BUBBLE_SIZE,
            bg=TRANSPARENT_KEY,
            highlightthickness=0,
            bd=0,
            cursor="hand2",
        )
        self.canvas.pack(fill="both", expand=True)

        self._photo_ref: ImageTk.PhotoImage | None = None
        self._canvas_img_id = self.canvas.create_image(0, 0, anchor="nw")
        self._redraw_bubble()

        # Sự kiện chuột trên bong bóng
        self.canvas.bind("<Enter>", self._on_bubble_enter)
        self.canvas.bind("<Leave>", self._on_bubble_leave)
        self.canvas.bind("<ButtonPress-1>", self._on_bubble_press)
        self.canvas.bind("<B1-Motion>", self._on_bubble_drag)
        self.canvas.bind("<ButtonRelease-1>", self._on_bubble_release)
        self.canvas.bind("<ButtonRelease-3>", self._show_context_menu)

        # Tạo Menu chuột phải
        self.ctx_menu = tk.Menu(self.root, tearoff=0, font=("Segoe UI", 9))

        # Tạo Cửa sổ Chat Popup nổi
        self._build_chat_popup()

        # Tin nhắn chào mừng ban đầu trong khung chat nổi
        self._append_system_welcome()

        # Khởi chạy System Tray, Hotkey toàn cục, IPC listener & bộ cập nhật KPI ngầm
        self.tray_icon: pystray.Icon | None = None
        self._mini_hwnd: int | None = None
        self._mini_launching: bool = False
        self._start_system_tray()
        self._start_global_hotkey_listener()
        self._start_ipc_listener()
        self.root.after(800, self._refresh_status_async)
        self.root.after(1500, self._prewarm_mini_window)
        self.root.after(6000, lambda: self._check_update_async(silent=True))

    # ==================== VỊ TRÍ & VẼ BONG BÓNG ====================

    def _load_initial_position(self) -> tuple[int, int]:
        wl, wt, wr, wb = get_work_area()
        default_x = wr - BUBBLE_SIZE - 24
        default_y = wb - BUBBLE_SIZE - 28
        if BUBBLE_POS_FILE.exists():
            try:
                data = json.loads(BUBBLE_POS_FILE.read_text(encoding="utf-8"))
                x = int(data.get("x", default_x))
                y = int(data.get("y", default_y))
                x = max(wl + 4, min(x, wr - BUBBLE_SIZE - 4))
                y = max(wt + 4, min(y, wb - BUBBLE_SIZE - 4))
                return x, y
            except Exception:
                pass
        return default_x, default_y

    def _save_position(self) -> None:
        try:
            ensure_directories()
            pos = {"x": self.root.winfo_x(), "y": self.root.winfo_y()}
            BUBBLE_POS_FILE.write_text(json.dumps(pos), encoding="utf-8")
        except Exception:
            pass

    def _redraw_bubble(self) -> None:
        pil_img = build_bubble_frame(
            target_size=BUBBLE_SIZE,
            badge_count=self.badge_count,
            hover=self.is_hover,
            thinking=self.is_thinking,
        )
        self._photo_ref = ImageTk.PhotoImage(pil_img)
        self.canvas.itemconfig(self._canvas_img_id, image=self._photo_ref)

    def _on_bubble_enter(self, _event=None) -> None:
        self.is_hover = True
        self._redraw_bubble()

    def _on_bubble_leave(self, _event=None) -> None:
        self.is_hover = False
        self._redraw_bubble()

    def _on_bubble_press(self, event) -> None:
        self._drag_start_root_x = event.x_root
        self._drag_start_root_y = event.y_root
        self._win_start_x = self.root.winfo_x()
        self._win_start_y = self.root.winfo_y()
        self._moved_during_drag = False

    def _on_bubble_drag(self, event) -> None:
        dx = event.x_root - self._drag_start_root_x
        dy = event.y_root - self._drag_start_root_y
        if abs(dx) >= 5 or abs(dy) >= 5:
            self._moved_during_drag = True
        wl, wt, wr, wb = get_work_area()
        nx = max(wl, min(self._win_start_x + dx, wr - BUBBLE_SIZE))
        ny = max(wt, min(self._win_start_y + dy, wb - BUBBLE_SIZE))
        self.root.geometry(f"{BUBBLE_SIZE}x{BUBBLE_SIZE}+{nx}+{ny}")
        if self.is_popup_open:
            self._position_popup_near_bubble()
        self._follow_mini_to_bubble(nx, ny)

    def _on_bubble_release(self, _event) -> None:
        if self._moved_during_drag:
            self._save_position()
            self._follow_mini_to_bubble(self.root.winfo_x(), self.root.winfo_y())
        else:
            self.toggle_popup()

    def _follow_mini_to_bubble(self, bx: int, by: int) -> None:
        """Di chuyển mượt cửa sổ KhoAI Mini đi theo bong bóng nếu đang mở (không cướp focus)."""
        hwnd = self._mini_hwnd
        if not hwnd:
            return
        try:
            import win32con
            import win32gui

            if not win32gui.IsWindow(hwnd) or not win32gui.IsWindowVisible(hwnd) or win32gui.IsIconic(hwnd):
                return
            l, t, r, b = win32gui.GetWindowRect(hwnd)
            pw, ph = r - l, b - t
            wl, wt, wr, wb = get_work_area()
            px = bx + BUBBLE_SIZE - pw
            if px < wl + 8:
                px = bx
            px = max(wl + 8, min(px, wr - pw - 8))
            py = (by - ph - 10) if by > (wt + wb) // 2 else (by + BUBBLE_SIZE + 10)
            py = max(wt + 8, min(py, wb - ph - 8))
            win32gui.SetWindowPos(
                hwnd,
                win32con.HWND_TOPMOST,
                px,
                py,
                0,
                0,
                win32con.SWP_NOSIZE | win32con.SWP_NOACTIVATE,
            )
        except Exception:
            pass

    # ==================== MENU CHUỘT PHẢI & KHAY HỆ THỐNG ====================

    def _show_context_menu(self, event) -> None:
        self.ctx_menu.delete(0, "end")
        self.ctx_menu.add_command(
            label="💬 Mở / Thu gọn khung Chat (Ctrl+Shift+K)",
            command=self.toggle_popup,
        )
        self.ctx_menu.add_command(
            label="🗖 Mở ứng dụng KhoAI toàn màn hình (Bảng Excel & SOP)",
            command=self.open_full_app,
        )
        self.ctx_menu.add_separator()
        self.ctx_menu.add_command(
            label="🔷 Cài đặt Tài khoản Tự động Đăng nhập SAP (ZMM07, MB51...)",
            command=self.open_sap_settings_dialog,
        )
        self.ctx_menu.add_command(
            label="⚙️ Cài đặt Gemini API Key & Mô hình AI",
            command=self.open_quick_settings_dialog,
        )
        self.ctx_menu.add_command(
            label="🔄 Làm mới dữ liệu Excel & Quy trình kho",
            command=self._reload_data_action,
        )
        self.ctx_menu.add_command(
            label=f"⬆️ Kiểm tra cập nhật ứng dụng (v{APP_VERSION})",
            command=lambda: self._check_update_async(silent=False),
        )
        auto_on = is_autostart_enabled()
        self.ctx_menu.add_command(
            label=f"🚀 Tự chạy khi khởi động máy: {'✓ ĐANG BẬT' if auto_on else '✗ ĐANG TẮT'}",
            command=self._toggle_autostart_action,
        )
        self.ctx_menu.add_separator()
        self.ctx_menu.add_command(
            label="👁️ Ẩn bong bóng xuống Khay hệ thống (góc đồng hồ)",
            command=self.hide_bubble_to_tray,
        )
        self.ctx_menu.add_command(
            label="❌ Thoát hoàn toàn KhoAI Assistant",
            command=self.quit_app,
        )
        self.ctx_menu.tk_popup(event.x_root, event.y_root)

    def _start_system_tray(self) -> None:
        tray_img = build_tray_image(64)

        def on_open(_icon, _item):
            self.root.after(0, self.show_bubble_and_popup)

        def on_full(_icon, _item):
            self.root.after(0, self.open_full_app)

        def on_toggle_bubble(_icon, _item):
            self.root.after(0, self.toggle_bubble_visibility)

        def on_autostart(_icon, _item):
            self.root.after(0, self._toggle_autostart_action)

        def on_exit(_icon, _item):
            self.root.after(0, self.quit_app)

        menu = pystray.Menu(
            pystray.MenuItem("💬 Mở khung Chat KhoAI (Ctrl+Shift+K)", on_open, default=True),
            pystray.MenuItem("🗖 Mở bảng Quản lý Kho & Excel/Sheets", on_full),
            pystray.MenuItem("👁️ Hiện / Ẩn Bong bóng trên màn hình", on_toggle_bubble),
            pystray.MenuItem(
                lambda _item: f"🚀 Tự chạy khi mở máy ({'Đang BẬT' if is_autostart_enabled() else 'Đang TẮT'})",
                on_autostart,
            ),
            pystray.Menu.SEPARATOR,
            pystray.MenuItem("❌ Thoát KhoAI Assistant", on_exit),
        )
        self.tray_icon = pystray.Icon("KhoAI_Assistant", tray_img, "KhoAI — Trợ lý AI Bộ phận Kho", menu)
        threading.Thread(target=self.tray_icon.run, daemon=True).start()

    def hide_bubble_to_tray(self) -> None:
        if self.is_popup_open:
            self.popup.withdraw()
            self.is_popup_open = False
        self.root.withdraw()
        self.is_bubble_hidden = True

    def toggle_bubble_visibility(self) -> None:
        if self.is_bubble_hidden:
            self.root.deiconify()
            self.root.attributes("-topmost", True)
            self.is_bubble_hidden = False
        else:
            self.hide_bubble_to_tray()

    def show_bubble_and_popup(self) -> None:
        if self.is_bubble_hidden:
            self.root.deiconify()
            self.root.attributes("-topmost", True)
            self.is_bubble_hidden = False
        if find_browser_exe() is not None:
            hwnd = self._find_mini_hwnd()
            if hwnd:
                self._place_and_focus_mini(hwnd, reposition=True)
            else:
                self._launch_mini_window()
            return
        if not self.is_popup_open:
            self._toggle_tk_popup()
        else:
            self.popup.lift()
            self.input_box.focus_force()

    # ==================== CỬA SỔ CHAT MINI (GIAO DIỆN WEB MỚI) ====================

    def _find_mini_hwnd(self, include_hidden: bool = True) -> int | None:
        try:
            import win32gui
        except Exception:
            return None
        if self._mini_hwnd and win32gui.IsWindow(self._mini_hwnd):
            return self._mini_hwnd
        found: list[int] = []

        def _cb(h, _):
            try:
                if (include_hidden or win32gui.IsWindowVisible(h)) and win32gui.GetWindowText(h).strip().startswith(MINI_TITLE):
                    found.append(h)
            except Exception:
                pass
            return True

        try:
            win32gui.EnumWindows(_cb, None)
        except Exception:
            return None
        if found:
            self._mini_hwnd = found[0]
            return found[0]
        return None

    def _calc_near_bubble(self, pw: int, ph: int) -> tuple[int, int]:
        wl, wt, wr, wb = get_work_area()
        bx = self.root.winfo_x()
        by = self.root.winfo_y()
        px = bx + BUBBLE_SIZE - pw
        if px < wl + 8:
            px = bx
        px = max(wl + 8, min(px, wr - pw - 8))
        if by > (wt + wb) // 2:
            py = by - ph - 10
        else:
            py = by + BUBBLE_SIZE + 10
        py = max(wt + 8, min(py, wb - ph - 8))
        return px, py

    def _place_and_focus_mini(self, hwnd: int, reposition: bool = True) -> None:
        try:
            import win32con
            import win32gui

            if win32gui.IsIconic(hwnd):
                win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)
            elif not win32gui.IsWindowVisible(hwnd):
                win32gui.ShowWindow(hwnd, win32con.SW_SHOW)
            flags = win32con.SWP_SHOWWINDOW
            x = y = w = h = 0
            if reposition:
                try:
                    dpi = ctypes.windll.user32.GetDpiForWindow(hwnd) or 96
                except Exception:
                    dpi = 96
                wl, wt, wr, wb = get_work_area()
                w = int(MINI_W * dpi / 96)
                h = min(int(MINI_H * dpi / 96), wb - wt - 16)
                x, y = self._calc_near_bubble(w, h)
            else:
                flags |= win32con.SWP_NOMOVE | win32con.SWP_NOSIZE
            win32gui.SetWindowPos(hwnd, win32con.HWND_TOPMOST, x, y, w, h, flags)
            try:
                win32gui.SetForegroundWindow(hwnd)
            except Exception:
                pass
        except Exception:
            pass

    def _prewarm_mini_window(self) -> None:
        """Tải sẵn cửa sổ KhoAI Mini ở chế độ ẩn ngay khi khởi động để bấm bong bóng là hiện lên TỨC THÌ (< 0.05s)."""
        if self._closing or find_browser_exe() is None:
            return
        if self._find_mini_hwnd(include_hidden=True):
            return
        self._launch_mini_window(start_hidden=True)

    def _launch_mini_window(self, start_hidden: bool = False) -> None:
        exe = find_browser_exe()
        if exe is None:
            if not start_hidden:
                self._toggle_tk_popup()
            return
        if self._mini_launching:
            return
        self._mini_launching = True
        x, y = (-32000, -32000) if start_hidden else self._calc_near_bubble(MINI_W, MINI_H)
        profile_dir = DATA_DIR / "mini_browser_profile"
        try:
            si = None
            if start_hidden:
                si = subprocess.STARTUPINFO()
                si.dwFlags |= subprocess.STARTF_USESHOWWINDOW
                si.wShowWindow = 7  # SW_SHOWMINNOACTIVE
            subprocess.Popen(
                [
                    str(exe),
                    f"--app={self.base_url}/?mini=1",
                    f"--window-size={MINI_W},{MINI_H}",
                    f"--window-position={x},{y}",
                    f"--user-data-dir={profile_dir}",
                    "--no-first-run",
                    "--no-default-browser-check",
                    "--disable-features=Translate,msEdgeTranslate",
                ],
                startupinfo=si,
                creationflags=subprocess.DETACHED_PROCESS | subprocess.CREATE_NEW_PROCESS_GROUP,
            )
        except Exception:
            self._mini_launching = False
            if not start_hidden:
                self._toggle_tk_popup()
            return

        def _wait_and_place():
            try:
                for _ in range(50):
                    time.sleep(0.2)
                    hwnd = self._find_mini_hwnd(include_hidden=True)
                    if hwnd:
                        if start_hidden:
                            try:
                                import win32con
                                import win32gui
                                win32gui.ShowWindow(hwnd, win32con.SW_HIDE)
                            except Exception:
                                pass
                        else:
                            self.root.after(0, lambda h=hwnd: self._place_and_focus_mini(h, reposition=True))
                            time.sleep(0.45)
                            self.root.after(0, lambda h=hwnd: self._place_and_focus_mini(h, reposition=True))
                        return
            finally:
                self._mini_launching = False

        threading.Thread(target=_wait_and_place, daemon=True).start()

    # ==================== CỬA SỔ CHAT POPUP NỔI ====================

    def _build_chat_popup(self) -> None:
        self.popup = tk.Toplevel(self.root)
        self.popup.withdraw()
        self.popup.overrideredirect(True)
        self.popup.attributes("-topmost", True)
        self.popup.configure(bg="#cbd5e1")

        # Khung viền mảnh, nền trắng sạch hiện đại
        outer = tk.Frame(self.popup, bg="#ffffff", bd=0)
        outer.pack(fill="both", expand=True, padx=1, pady=1)

        # 1. Thanh tiêu đề tối giản nền trắng
        hdr_bg = "#ffffff"
        header = tk.Frame(outer, bg=hdr_bg, height=52)
        header.pack(side="top", fill="x")
        header.pack_propagate(False)

        btn_box = tk.Frame(header, bg=hdr_bg)
        btn_box.pack(side="right", padx=8)

        self._make_header_btn(btn_box, "SAP", self.open_sap_settings_dialog).pack(side="left", padx=2)
        self._make_header_btn(btn_box, "Mở rộng", self.open_full_app).pack(side="left", padx=2)
        self._make_header_btn(btn_box, "⚙", self.open_quick_settings_dialog).pack(side="left", padx=2)
        self._make_header_btn(btn_box, "↻", self._reset_chat).pack(side="left", padx=2)
        self._make_header_btn(btn_box, "✕", self._toggle_tk_popup, fg="#64748b", active_bg="#fee2e2", active_fg="#dc2626").pack(side="left", padx=(2, 0))

        self._hdr_avatar_ref = ImageTk.PhotoImage(build_header_avatar(34, bg_rgb=(255, 255, 255)))
        lbl_avatar = tk.Label(header, image=self._hdr_avatar_ref, bg=hdr_bg, bd=0)
        lbl_avatar.pack(side="left", padx=(10, 6), pady=8)

        title_frame = tk.Frame(header, bg=hdr_bg)
        title_frame.pack(side="left", padx=0, fill="both", expand=True)

        lbl_title = tk.Label(
            title_frame,
            text="KhoAI",
            font=("Segoe UI", 10, "bold"),
            fg="#0f172a",
            bg=hdr_bg,
            anchor="w",
        )
        lbl_title.pack(anchor="w", pady=(7, 0))

        self.lbl_status = tk.Label(
            title_frame,
            text="● Đang kết nối...",
            font=("Segoe UI", 8),
            fg="#059669",
            bg=hdr_bg,
            anchor="w",
        )
        self.lbl_status.pack(anchor="w")

        for w in (header, lbl_avatar, title_frame, lbl_title, self.lbl_status):
            w.bind("<ButtonPress-1>", self._start_popup_drag)
            w.bind("<B1-Motion>", self._do_popup_drag)

        tk.Frame(outer, bg="#e2e8f0", height=1).pack(side="top", fill="x")

        # 2. Thanh chỉ số KPI mảnh, gọn
        self.kpi_strip = tk.Frame(outer, bg="#f8fafc", padx=12, pady=4)
        self.kpi_strip.pack(side="top", fill="x")
        self.lbl_kpi = tk.Label(
            self.kpi_strip,
            text="Vật tư: -- · Cảnh báo: -- · Giao dịch: --",
            font=("Segoe UI", 8),
            fg="#64748b",
            bg="#f8fafc",
        )
        self.lbl_kpi.pack(anchor="w")

        # 3. Các nút gợi ý nhanh đồng bộ tông trung tính sạch sẽ
        quick_bar = tk.Frame(outer, bg="#ffffff", padx=10, pady=6)
        quick_bar.pack(side="top", fill="x")
        quick_items = [
            ("ZMM07 Block", "Liệt kê các lô vật tư đang có Blocked Stock > 0 trên ZMM07"),
            ("Thép / Sơn", "Tra cứu tồn kho Thép tấm Q355B và Sơn tại Kho Khí Dầu VLH"),
            ("Ảnh / PDF", "Tìm link hình ảnh dự án Hùng Vương trong kho Hình ảnh - PDF"),
            ("Nhân sự", "Phòng Kho hiện có bao nhiêu nhân sự đang làm việc?"),
        ]
        for label, prompt in quick_items:
            b = tk.Button(
                quick_bar,
                text=label,
                font=("Segoe UI", 8),
                fg="#334155",
                bg="#f1f5f9",
                activebackground="#e2e8f0",
                activeforeground="#0f172a",
                relief="flat",
                padx=8,
                pady=3,
                cursor="hand2",
                command=lambda p=prompt: self._send_message(p),
            )
            b.pack(side="left", padx=(0, 5))

        tk.Frame(outer, bg="#e2e8f0", height=1).pack(side="top", fill="x")

        # 5. Khung nhập chat tối giản ở đáy
        composer = tk.Frame(outer, bg="#ffffff", padx=10, pady=8)
        composer.pack(side="bottom", fill="x")
        tk.Frame(outer, bg="#e2e8f0", height=1).pack(side="bottom", fill="x")

        self.send_btn = tk.Button(
            composer,
            text="Gửi",
            font=("Segoe UI", 9, "bold"),
            fg="#ffffff",
            bg="#2563eb",
            activebackground="#1d4ed8",
            activeforeground="#ffffff",
            relief="flat",
            padx=14,
            pady=7,
            cursor="hand2",
            command=self._submit_from_box,
        )
        self.send_btn.pack(side="right")

        self.placeholder_text = "Nhập câu hỏi về tồn kho, vật tư, chứng từ..."
        self._has_placeholder = True
        self.input_box = tk.Text(
            composer,
            height=2,
            width=10,
            wrap="word",
            font=("Segoe UI", 9),
            bg="#f8fafc",
            fg="#94a3b8",
            relief="flat",
            bd=0,
            highlightthickness=1,
            highlightbackground="#cbd5e1",
            highlightcolor="#2563eb",
            padx=8,
            pady=6,
        )
        self.input_box.insert("1.0", self.placeholder_text)
        self.input_box.pack(side="left", fill="x", expand=True, padx=(0, 8))
        self.input_box.bind("<Button-1>", self._clear_placeholder)
        self.input_box.bind("<KeyPress>", self._on_input_keypress)
        self.input_box.bind("<FocusOut>", self._restore_placeholder)
        self.input_box.bind("<Return>", self._on_enter_key)

        # 4. Vùng hiển thị hội thoại nền trắng thoáng mắt
        chat_frame = tk.Frame(outer, bg="#ffffff")
        chat_frame.pack(side="top", fill="both", expand=True)

        scrollbar = tk.Scrollbar(chat_frame, width=10)
        scrollbar.pack(side="right", fill="y")

        self.chat_text = tk.Text(
            chat_frame,
            height=1,
            wrap="word",
            bg="#ffffff",
            fg="#1e293b",
            font=("Segoe UI", 9),
            padx=14,
            pady=10,
            relief="flat",
            state="disabled",
            yscrollcommand=scrollbar.set,
            spacing1=2,
            spacing3=4,
        )
        self.chat_text.pack(side="left", fill="both", expand=True)
        scrollbar.config(command=self.chat_text.yview)

        # Định dạng văn bản tối giản, dễ đọc
        self.chat_text.tag_configure(
            "user_hdr",
            font=("Segoe UI", 8, "bold"),
            foreground="#64748b",
            justify="right",
            spacing1=10,
            spacing3=1,
        )
        self.chat_text.tag_configure(
            "user_msg",
            font=("Segoe UI", 9),
            foreground="#1e293b",
            background="#eff6ff",
            justify="right",
            lmargin1=64,
            lmargin2=64,
            rmargin=4,
            spacing1=4,
            spacing3=6,
        )
        self.chat_text.tag_configure(
            "ai_hdr",
            font=("Segoe UI", 8, "bold"),
            foreground="#0f766e",
            spacing1=10,
            spacing3=2,
        )
        self.chat_text.tag_configure(
            "trace",
            font=("Segoe UI", 8, "italic"),
            foreground="#94a3b8",
            spacing1=2,
            spacing3=4,
        )
        self.chat_text.tag_configure("h3", font=("Segoe UI", 9, "bold"), foreground="#0f172a", spacing1=6, spacing3=2)
        self.chat_text.tag_configure("bold", font=("Segoe UI", 9, "bold"), foreground="#0f172a")
        self.chat_text.tag_configure("italic", font=("Segoe UI", 9, "italic"), foreground="#334155")
        self.chat_text.tag_configure("code", font=("Consolas", 8, "bold"), foreground="#1d4ed8", background="#f1f5f9")
        self.chat_text.tag_configure("table_row", font=("Consolas", 8), foreground="#334155", background="#f8fafc", lmargin1=4, lmargin2=4)
        self.chat_text.tag_configure("quote", font=("Segoe UI", 8, "italic"), foreground="#64748b", lmargin1=10, lmargin2=10)
        self.chat_text.tag_configure("alert_red", font=("Segoe UI", 9, "bold"), foreground="#dc2626")
        self.chat_text.tag_configure("alert_green", font=("Segoe UI", 9, "bold"), foreground="#059669")
        self._link_counter = 0

    def _clear_placeholder(self, _event=None) -> None:
        if getattr(self, "_has_placeholder", False):
            self.input_box.delete("1.0", "end")
            self.input_box.configure(fg="#0f172a")
            self._has_placeholder = False

    def _on_input_keypress(self, event) -> None:
        if getattr(self, "_has_placeholder", False) and event.keysym not in {"Shift_L", "Shift_R", "Control_L", "Control_R", "Alt_L", "Alt_R"}:
            self._clear_placeholder()

    def _restore_placeholder(self, _event=None) -> None:
        if not self.input_box.get("1.0", "end").strip() and not getattr(self, "_has_placeholder", False):
            self.input_box.insert("1.0", self.placeholder_text)
            self.input_box.configure(fg="#94a3b8")
            self._has_placeholder = True

    def _make_header_btn(
        self,
        parent,
        text: str,
        cmd,
        bg: str = "#f1f5f9",
        fg: str = "#334155",
        active_bg: str = "#e2e8f0",
        active_fg: str = "#0f172a",
    ) -> tk.Button:
        return tk.Button(
            parent,
            text=text,
            font=("Segoe UI", 8, "bold"),
            fg=fg,
            bg=bg,
            activebackground=active_bg,
            activeforeground=active_fg,
            relief="flat",
            padx=7,
            pady=3,
            cursor="hand2",
            command=cmd,
        )

    def _start_popup_drag(self, event) -> None:
        self._p_drag_x = event.x_root - self.popup.winfo_x()
        self._p_drag_y = event.y_root - self.popup.winfo_y()

    def _do_popup_drag(self, event) -> None:
        wl, wt, wr, wb = get_work_area()
        nx = max(wl, min(event.x_root - self._p_drag_x, wr - POPUP_W))
        ny = max(wt, min(event.y_root - self._p_drag_y, wb - POPUP_H))
        self.popup.geometry(f"{POPUP_W}x{POPUP_H}+{nx}+{ny}")

    def _position_popup_near_bubble(self) -> None:
        wl, wt, wr, wb = get_work_area()
        bx = self.root.winfo_x()
        by = self.root.winfo_y()

        avail_h = max(420, wb - wt - 30)
        ph = min(POPUP_H, avail_h)
        pw = min(POPUP_W, max(380, wr - wl - 24))

        # Mở gọn phía dưới hoặc phía trên bong bóng tùy vị trí bong bóng đang đứng trên màn hình
        px = bx + BUBBLE_SIZE - pw
        if px < wl + 8:
            px = bx
        px = max(wl + 8, min(px, wr - pw - 8))

        if by > (wt + wb) // 2:
            py = max(wt + 8, by - ph - 10)
        else:
            py = min(by + BUBBLE_SIZE + 10, wb - ph - 8)
        py = max(wt + 8, min(py, wb - ph - 8))

        self.popup.geometry(f"{pw}x{ph}+{px}+{py}")

    def toggle_popup(self) -> None:
        """Bấm bong bóng: mở / thu nhỏ cửa sổ chat mini (giao diện web mới). Không có Edge/Chrome thì dùng khung Tkinter cũ."""
        if find_browser_exe() is None:
            self._toggle_tk_popup()
            return
        hwnd = self._find_mini_hwnd()
        if not hwnd:
            self._launch_mini_window()
            return
        try:
            import win32con
            import win32gui

            if win32gui.IsWindowVisible(hwnd) and not win32gui.IsIconic(hwnd):
                win32gui.ShowWindow(hwnd, win32con.SW_HIDE)
                return
        except Exception:
            pass
        self._place_and_focus_mini(hwnd, reposition=True)

    def _toggle_tk_popup(self) -> None:
        if self.is_popup_open:
            self.popup.withdraw()
            self.is_popup_open = False
        else:
            self._position_popup_near_bubble()
            self.popup.deiconify()
            self.popup.attributes("-topmost", True)
            self.popup.lift()
            self.is_popup_open = True
            self.input_box.focus_force()
            self._refresh_status_async()

    # ==================== HIỂN THỊ & GỬI TIN NHẮN CHAT ====================

    def _append_system_welcome(self) -> None:
        from app.lan_publisher import get_host_lan_ip
        lan_url = f"http://{get_host_lan_ip()}:{self.port}"
        self.chat_text.configure(state="normal")
        self.chat_text.delete("1.0", "end")
        self.chat_text.insert("end", "🏭 KhoAI LAN Server — Trợ lý PHÒNG KHO sẵn sàng!\n", "h3")
        self.chat_text.insert(
            "end",
            "• Dữ liệu chuẩn hóa: 5 Google Sheets (các tab chính) + Nhân sự PHÒNG KHO + 02-Report + DATA_BO_SUNG + HỒ SƠ ISO.\n"
            "• Máy đồng nghiệp dùng chung tại: ",
        )
        self.chat_text.insert("end", lan_url, "code")
        self.chat_text.insert("end", " (hoặc mở ")
        self.chat_text.insert("end", r"04-KHO\KhoAI\Mo_KhoAI_App.bat", "code")
        self.chat_text.insert("end", ")\n• Phím tắt gọi nhanh: ")
        self.chat_text.insert("end", "Ctrl + Shift + K", "code")
        self.chat_text.insert("end", "\n\n")
        self.chat_text.configure(state="disabled")

    def _on_enter_key(self, event):
        # Shift + Enter để xuống dòng, Enter để gửi ngay
        if event.state & 0x0001:
            return None
        self._submit_from_box()
        return "break"

    def _submit_from_box(self) -> None:
        if getattr(self, "_has_placeholder", False):
            return
        msg = self.input_box.get("1.0", "end").strip()
        if not msg or self.is_thinking:
            return
        self.input_box.delete("1.0", "end")
        self._send_message(msg)

    def _send_message(self, msg: str) -> None:
        if self.is_thinking:
            return
        self.is_thinking = True
        self.send_btn.configure(state="disabled", text="...")
        self._redraw_bubble()

        self.chat_text.configure(state="normal")
        self.chat_text.insert("end", "Bạn\n", "user_hdr")
        self.chat_text.insert("end", f"  {msg}  \n", "user_msg")
        self.chat_text.insert("end", "⏳ Đang tra cứu dữ liệu kho...\n", "trace")
        self.chat_text.see("end")
        self.chat_text.configure(state="disabled")

        threading.Thread(target=self._chat_worker, args=(msg,), daemon=True).start()

    def _chat_worker(self, msg: str) -> None:
        accumulated = ""
        traces: list[dict[str, Any]] = []
        started_ui = False
        elapsed_sec = 0.0

        try:
            with httpx.stream(
                "POST",
                f"{self.base_url}/api/chat/stream",
                json={"message": msg, "session_id": self.session_id},
                timeout=60.0,
            ) as resp:
                if resp.status_code != 200:
                    err_txt = resp.read().decode("utf-8", errors="replace")
                    self.root.after(0, lambda: self._render_ai_reply(f"⚠️ Lỗi xử lý: {err_txt}", [], 0.0))
                    return

                for line in resp.iter_lines():
                    if not line:
                        continue
                    try:
                        evt = json.loads(line)
                    except Exception:
                        continue
                    etype = evt.get("type")
                    if not started_ui and etype in {"trace", "delta", "replace"}:
                        started_ui = True
                        self.root.after(0, self._begin_streaming_reply_ui)

                    if etype == "trace":
                        tr = evt["trace"]
                        traces.append(tr)
                        self.root.after(0, lambda t=tr: self._append_stream_trace_ui(t))
                    elif etype == "delta":
                        chunk = evt.get("text", "")
                        accumulated += chunk
                        self.root.after(0, lambda c=chunk: self._append_stream_chunk_ui(c))
                    elif etype == "replace":
                        accumulated = evt.get("text", "")
                        self.root.after(0, lambda txt=accumulated: self._replace_stream_body_ui(txt))
                    elif etype == "done":
                        elapsed_sec = float(evt.get("elapsed_sec") or 0.0)

            self.root.after(0, lambda: self._finalize_stream_reply_ui(accumulated, traces, elapsed_sec))
        except Exception as exc:
            err_reply = f"⚠️ Không thể kết nối máy chủ nội bộ KhoAI: {exc}"
            self.root.after(0, lambda: self._render_ai_reply(err_reply, [], 0.0))

    def _begin_streaming_reply_ui(self) -> None:
        self.chat_text.configure(state="normal")
        content = self.chat_text.get("1.0", "end")
        wait_marker = "⏳ Đang tra cứu dữ liệu kho..."
        idx = content.rfind(wait_marker)
        if idx != -1:
            line_no = content[:idx].count("\n") + 1
            self.chat_text.delete(f"{line_no}.0", f"{line_no + 1}.0")
        self.chat_text.insert("end", "KhoAI\n", "ai_hdr")
        # Đánh dấu điểm bắt đầu nội dung stream để khi xong sẽ định dạng lại gọn sạch
        self.chat_text.mark_set("stream_body_start", "end-1c")
        self.chat_text.mark_gravity("stream_body_start", "left")
        self.chat_text.see("end")
        self.chat_text.configure(state="disabled")

    def _append_stream_trace_ui(self, tr: dict[str, Any]) -> None:
        self.chat_text.configure(state="normal")
        ins_pos = "stream_body_start" if "stream_body_start" in self.chat_text.mark_names() else "end"
        self.chat_text.insert(ins_pos, f"· {tr.get('label', '')}: {tr.get('summary', '')}\n", "trace")
        self.chat_text.see("end")
        self.chat_text.configure(state="disabled")

    def _append_stream_chunk_ui(self, chunk: str) -> None:
        self.chat_text.configure(state="normal")
        self.chat_text.insert("end", chunk)
        self.chat_text.see("end")
        self.chat_text.configure(state="disabled")

    def _replace_stream_body_ui(self, text: str) -> None:
        self.chat_text.configure(state="normal")
        if "stream_body_start" in self.chat_text.mark_names():
            self.chat_text.delete("stream_body_start", "end")
            self.chat_text.insert("end", "\n" + text if text else "")
        self.chat_text.see("end")
        self.chat_text.configure(state="disabled")

    def _finalize_stream_reply_ui(self, markdown_text: str, traces: list[dict[str, Any]], elapsed_sec: float) -> None:
        self.is_thinking = False
        self.send_btn.configure(state="normal", text="Gửi")
        self._redraw_bubble()

        self.chat_text.configure(state="normal")
        if "stream_body_start" in self.chat_text.mark_names():
            self.chat_text.delete("stream_body_start", "end")
            self.chat_text.mark_unset("stream_body_start")
            self.chat_text.insert("end", "\n")
        else:
            self.chat_text.insert("end", "KhoAI\n", "ai_hdr")

        self._insert_formatted_markdown(markdown_text)
        if elapsed_sec > 0:
            self.chat_text.insert("end", f"{elapsed_sec}s\n", "trace")
        self.chat_text.insert("end", "\n")
        self.chat_text.see("end")
        self.chat_text.configure(state="disabled")

    def _render_ai_reply(self, markdown_text: str, traces: list[dict[str, Any]], elapsed_sec: float = 0.0) -> None:
        self.is_thinking = False
        self.send_btn.configure(state="normal", text="Gửi")
        self._redraw_bubble()

        self.chat_text.configure(state="normal")
        content = self.chat_text.get("1.0", "end")
        wait_marker = "⏳ Đang tra cứu dữ liệu kho..."
        idx = content.rfind(wait_marker)
        if idx != -1:
            line_no = content[:idx].count("\n") + 1
            self.chat_text.delete(f"{line_no}.0", f"{line_no + 1}.0")

        self.chat_text.insert("end", "KhoAI\n", "ai_hdr")
        self._insert_formatted_markdown(markdown_text)
        if elapsed_sec > 0:
            self.chat_text.insert("end", f"{elapsed_sec}s\n", "trace")
        self.chat_text.insert("end", "\n")
        self.chat_text.see("end")
        self.chat_text.configure(state="disabled")

    def _insert_formatted_markdown(self, md: str) -> None:
        lines = md.replace("\r\n", "\n").split("\n")
        for line in lines:
            s = line.strip()
            if not s:
                self.chat_text.insert("end", "\n")
                continue

            # Dòng phân cách bảng |---|---|
            if re.match(r"^\|?[\s:-]+\|[\s|:-]*$", s):
                continue

            # Dòng bảng dữ liệu Markdown -> định dạng gọn gàng dễ đọc (vẫn giữ link bấm được nếu có URL)
            if s.startswith("|") and s.endswith("|"):
                if "http://" in s or "https://" in s:
                    raw_cells = [c.strip() for c in s.strip("|").split("|")]
                    self.chat_text.insert("end", " ")
                    for idx_c, cell_str in enumerate(raw_cells):
                        if idx_c > 0:
                            self.chat_text.insert("end", " │ ", "table_row")
                        self._insert_inline_tokens(cell_str)
                    self.chat_text.insert("end", "\n")
                else:
                    cells = [c.strip().replace("**", "").replace("`", "") for c in s.strip("|").split("|")]
                    row_txt = " │ ".join(cells)
                    self.chat_text.insert("end", f" {row_txt}\n", "table_row")
                continue

            if re.match(r"^#{1,6}\s+", s):
                clean_h = s.lstrip("#").strip().replace("**", "")
                self.chat_text.insert("end", f"{clean_h}\n", "h3")
                continue

            if s.startswith("- ") or s.startswith("* "):
                self.chat_text.insert("end", "  • ")
                self._insert_inline_tokens(s[2:].strip() + "\n")
                continue

            if s.startswith(">"):
                clean_q = s.lstrip(">").strip().replace("**", "")
                self.chat_text.insert("end", f"{clean_q}\n", "quote")
                continue

            # Chèn inline bold & code
            self._insert_inline_tokens(s + "\n")

    def _insert_clickable_url(self, label: str, url: str) -> None:
        self._link_counter += 1
        tag_name = f"url_link_{self._link_counter}"
        self.chat_text.tag_configure(
            tag_name,
            font=("Segoe UI", 9, "bold", "underline"),
            foreground="#2563eb",
        )
        self.chat_text.tag_bind(tag_name, "<Enter>", lambda _e: self.chat_text.configure(cursor="hand2"))
        self.chat_text.tag_bind(tag_name, "<Leave>", lambda _e: self.chat_text.configure(cursor=""))
        self.chat_text.tag_bind(tag_name, "<Button-1>", lambda _e, u=url: webbrowser.open(u))
        self.chat_text.insert("end", f"{label} ↗", tag_name)

    def _insert_inline_tokens(self, text: str) -> None:
        pattern = re.compile(r"(\[[^\]]+\]\(https?://[^\s)]+\)|https?://[^\s)]+|`[^`]+`|\*\*[^*]+\*\*|\*[^*\n]+\*)")
        pos = 0
        for m in pattern.finditer(text):
            if m.start() > pos:
                self.chat_text.insert("end", text[pos : m.start()])
            tok = m.group(0)
            if tok.startswith("[") and "](" in tok:
                lbl, url = tok[1:-1].split("](", 1)
                self._insert_clickable_url(lbl, url)
            elif tok.startswith("http://") or tok.startswith("https://"):
                self._insert_clickable_url("Mở liên kết", tok)
            elif tok.startswith("`"):
                self.chat_text.insert("end", tok[1:-1], "code")
            elif tok.startswith("**"):
                inner = tok[2:-2]
                if any(k in inner.lower() for k in ("cần nhập gấp", "sắp hết", "cận date", "lệch thiếu", "block")):
                    self.chat_text.insert("end", inner, "alert_red")
                elif any(k in inner.lower() for k in ("hoàn thành", "đủ tồn", "đạt chuẩn")):
                    self.chat_text.insert("end", inner, "alert_green")
                else:
                    self.chat_text.insert("end", inner, "bold")
            else:
                self.chat_text.insert("end", tok[1:-1], "italic")
            pos = m.end()
        if pos < len(text):
            self.chat_text.insert("end", text[pos:])

    def _reset_chat(self) -> None:
        try:
            httpx.post(f"{self.base_url}/api/chat/reset", json={"session_id": self.session_id}, timeout=3.0)
        except Exception:
            pass
        self.session_id = f"desktop_{int(time.time())}"
        self._append_system_welcome()

    # ==================== HÀNH ĐỘNG HỆ THỐNG & CÀI ĐẶT NHANH ====================

    def open_full_app(self) -> None:
        open_app_window(self.base_url)

    def _check_update_async(self, silent: bool = False) -> None:
        def worker():
            info = check_for_update()
            self.root.after(0, lambda: self._handle_update_check_result(info, silent))

        threading.Thread(target=worker, daemon=True).start()

    def _handle_update_check_result(self, info: dict[str, Any], silent: bool) -> None:
        if info.get("available"):
            latest = info.get("latest_version", "")
            notes = info.get("notes") or "Cập nhật tính năng và tối ưu hệ thống."
            ans = messagebox.askyesno(
                "Cập nhật KhoAI Assistant",
                f"Đã có bản cập nhật mới: v{latest} (hiện tại: v{APP_VERSION}).\n\n"
                f"Nội dung: {notes}\n\n"
                "Bạn có muốn tự động cập nhật và khởi động lại ngay không?\n"
                "(Toàn bộ dữ liệu và cấu hình trên máy sẽ được giữ nguyên.)",
            )
            if ans:
                ok, msg = stage_and_launch_updater(info.get("zip_path", ""))
                if ok:
                    self.quit_app()
                else:
                    messagebox.showwarning("Cập nhật KhoAI", msg)
            return

        if not silent:
            if info.get("error"):
                messagebox.showwarning(
                    "Kiểm tra cập nhật",
                    f"Không thể kết nối thư mục cập nhật:\n{info.get('releases_dir')}\n\nChi tiết: {info['error']}",
                )
            else:
                messagebox.showinfo(
                    "Kiểm tra cập nhật",
                    f"Bạn đang dùng phiên bản mới nhất (v{APP_VERSION}).",
                )

    def _reload_data_action(self) -> None:
        def worker():
            try:
                httpx.post(f"{self.base_url}/api/data/reload", timeout=10.0)
            except Exception:
                pass
            self.root.after(0, self._refresh_status_async)

        threading.Thread(target=worker, daemon=True).start()

    def _toggle_autostart_action(self) -> None:
        new_state = not is_autostart_enabled()
        ok = set_autostart(new_state)
        if ok:
            state_txt = "BẬT tự động chạy khi mở máy tính" if new_state else "TẮT tự động chạy khi mở máy tính"
            messagebox.showinfo("KhoAI Assistant", f"Đã {state_txt} thành công!")
        else:
            messagebox.showwarning("KhoAI Assistant", "Không thể cập nhật thiết lập khởi động cùng Windows.")

    def open_sap_settings_dialog(self) -> None:
        dlg = tk.Toplevel(self.root)
        dlg.title("Cấu hình Tự động Đăng nhập SAP GUI")
        dlg.attributes("-topmost", True)
        dlg.configure(bg="#ffffff", padx=18, pady=14)
        dlg.resizable(False, False)

        cfg = load_sap_config(include_decrypted_password=False)
        conns = [c["name"] for c in cfg.get("discovered_connections", [])]

        tk.Label(
            dlg,
            text="🔷 Cấu hình Tự mở & Đăng nhập SAP GUI",
            font=("Segoe UI", 11, "bold"),
            fg="#0f172a",
            bg="#ffffff",
        ).pack(anchor="w", pady=(0, 4))

        hint_conn = f" (Gợi ý trên máy: {', '.join(conns[:3])})" if conns else ""
        tk.Label(dlg, text=f"Tên kết nối trong SAP Logon{hint_conn}:", font=("Segoe UI", 9, "bold"), bg="#ffffff").pack(anchor="w")
        conn_entry = tk.Entry(dlg, width=48, font=("Segoe UI", 9))
        conn_entry.insert(0, cfg.get("connection_name", ""))
        conn_entry.pack(fill="x", pady=(2, 8))

        row1 = tk.Frame(dlg, bg="#ffffff")
        row1.pack(fill="x", pady=(0, 8))
        tk.Label(row1, text="Client:", font=("Segoe UI", 9, "bold"), bg="#ffffff").pack(side="left")
        client_entry = tk.Entry(row1, width=10, font=("Segoe UI", 9))
        client_entry.insert(0, cfg.get("client", ""))
        client_entry.pack(side="left", padx=(4, 14))

        tk.Label(row1, text="Plant mặc định:", font=("Segoe UI", 9, "bold"), bg="#ffffff").pack(side="left")
        plant_entry = tk.Entry(row1, width=10, font=("Segoe UI", 9))
        plant_entry.insert(0, cfg.get("default_plant", ""))
        plant_entry.pack(side="left", padx=(4, 14))

        tk.Label(row1, text="SLoc:", font=("Segoe UI", 9, "bold"), bg="#ffffff").pack(side="left")
        sloc_entry = tk.Entry(row1, width=10, font=("Segoe UI", 9))
        sloc_entry.insert(0, cfg.get("default_sloc", ""))
        sloc_entry.pack(side="left", padx=(4, 0))

        tk.Label(dlg, text="Tài khoản SAP (Username):", font=("Segoe UI", 9, "bold"), bg="#ffffff").pack(anchor="w")
        user_entry = tk.Entry(dlg, width=48, font=("Segoe UI", 9))
        user_entry.insert(0, cfg.get("username", ""))
        user_entry.pack(fill="x", pady=(2, 8))

        pwd_lbl = "Đã lưu mã hóa DPAPI (để trống nếu giữ nguyên)" if cfg.get("has_password") else "Chưa lưu"
        tk.Label(dlg, text=f"Mật khẩu SAP ({pwd_lbl}):", font=("Segoe UI", 9, "bold"), bg="#ffffff").pack(anchor="w")
        pwd_entry = tk.Entry(dlg, width=48, show="*", font=("Segoe UI", 9))
        pwd_entry.pack(fill="x", pady=(2, 8))

        tk.Label(dlg, text="Các T-Code Z tùy chỉnh được phép (cách dấu phẩy):", font=("Segoe UI", 9, "bold"), bg="#ffffff").pack(anchor="w")
        tc_entry = tk.Entry(dlg, width=48, font=("Segoe UI", 9))
        tc_entry.insert(0, ", ".join(cfg.get("extra_allowed_tcodes", ["ZMM07"])))
        tc_entry.pack(fill="x", pady=(2, 8))

        auto_var = tk.BooleanVar(value=bool(cfg.get("auto_login", True)))
        tk.Checkbutton(
            dlg,
            text="Tự mở SAP Logon và tự điền User/Password khi chưa mở SAP",
            variable=auto_var,
            bg="#ffffff",
            font=("Segoe UI", 9),
        ).pack(anchor="w", pady=(0, 10))

        status_lbl = tk.Label(dlg, text="", font=("Segoe UI", 8, "bold"), bg="#ffffff", fg="#0284c7", wraplength=380, justify="left")
        status_lbl.pack(anchor="w", pady=(0, 8))

        btn_row = tk.Frame(dlg, bg="#ffffff")
        btn_row.pack(fill="x")

        def collect_updates() -> dict[str, Any]:
            upd: dict[str, Any] = {
                "connection_name": conn_entry.get().strip(),
                "client": client_entry.get().strip(),
                "default_plant": plant_entry.get().strip(),
                "default_sloc": sloc_entry.get().strip(),
                "username": user_entry.get().strip(),
                "extra_allowed_tcodes": tc_entry.get().strip(),
                "auto_login": auto_var.get(),
            }
            if pwd_entry.get().strip():
                upd["password"] = pwd_entry.get().strip()
            return upd

        def on_save():
            save_sap_config(collect_updates())
            status_lbl.configure(text="✅ Đã mã hóa & lưu cấu hình SAP thành công!", fg="#059669")
            dlg.after(700, dlg.destroy)

        def on_test():
            save_sap_config(collect_updates())
            status_lbl.configure(text="⏳ Đang mở / kết nối SAP GUI...", fg="#0284c7")
            dlg.update_idletasks()

            def worker():
                try:
                    r = httpx.post(f"{self.base_url}/api/sap/test", timeout=28.0)
                    body = r.json()
                    if r.status_code == 200:
                        msg = f"✅ {body.get('message', 'Kết nối thành công!')}"
                        color = "#059669"
                    else:
                        msg = f"❌ {body.get('detail', 'Không kết nối được')}"
                        color = "#dc2626"
                except Exception as exc:
                    msg = f"❌ {exc}"
                    color = "#dc2626"
                self.root.after(0, lambda: status_lbl.configure(text=msg, fg=color))

            threading.Thread(target=worker, daemon=True).start()

        tk.Button(
            btn_row,
            text="💾 Lưu cấu hình",
            font=("Segoe UI", 9, "bold"),
            bg="#0284c7",
            fg="#ffffff",
            relief="flat",
            padx=12,
            pady=6,
            command=on_save,
        ).pack(side="right")
        tk.Button(
            btn_row,
            text="🔌 Lưu & Đăng nhập thử",
            font=("Segoe UI", 9, "bold"),
            bg="#e0f2fe",
            fg="#0369a1",
            relief="flat",
            padx=10,
            pady=6,
            command=on_test,
        ).pack(side="right", padx=6)
        tk.Button(
            btn_row,
            text="Đóng",
            font=("Segoe UI", 9),
            bg="#e2e8f0",
            relief="flat",
            padx=10,
            pady=6,
            command=dlg.destroy,
        ).pack(side="left")
        tk.Button(
            btn_row,
            text="📂 Thư mục nhận Excel SAP",
            font=("Segoe UI", 8, "bold"),
            bg="#f1f5f9",
            fg="#334155",
            relief="flat",
            padx=8,
            pady=6,
            command=lambda: os.startfile(str(EXCEL_DIR)),
        ).pack(side="left", padx=6)

    def open_quick_settings_dialog(self) -> None:
        dlg = tk.Toplevel(self.root)
        dlg.title("Cấu hình KhoAI Assistant")
        dlg.attributes("-topmost", True)
        dlg.configure(bg="#ffffff", padx=18, pady=16)
        dlg.resizable(False, False)

        settings = get_settings()

        tk.Label(dlg, text="⚙️ Cấu hình Gemini AI & Khởi động", font=("Segoe UI", 11, "bold"), bg="#ffffff").pack(anchor="w", pady=(0, 10))

        status_txt = f"Đã lưu ({settings['masked_api_key']})" if settings["has_api_key"] else "Chưa cài đặt"
        tk.Label(dlg, text=f"Gemini API Key (Hiện tại: {status_txt}):", font=("Segoe UI", 9, "bold"), bg="#ffffff").pack(anchor="w")
        key_entry = tk.Entry(dlg, width=46, show="*", font=("Segoe UI", 9))
        key_entry.pack(fill="x", pady=(3, 10))

        tk.Label(dlg, text="Mô hình Gemini:", font=("Segoe UI", 9, "bold"), bg="#ffffff").pack(anchor="w")
        model_var = tk.StringVar(value=settings["model"])
        model_menu = tk.OptionMenu(
            dlg,
            model_var,
            "gemini-4-hydrogen",
            "gemini-4-argon",
            "gemini-4-carbon",
            "gemini-3.5-flash-lite",
            "gemini-3.1-flash-lite",
        )
        model_menu.config(font=("Segoe UI", 9), bg="#f8fafc")
        model_menu.pack(fill="x", pady=(3, 10))

        auto_var = tk.BooleanVar(value=is_autostart_enabled())
        tk.Checkbutton(
            dlg,
            text="Tự động chạy và hiện bong bóng chat khi khởi động Windows",
            variable=auto_var,
            bg="#ffffff",
            font=("Segoe UI", 9),
        ).pack(anchor="w", pady=(0, 14))

        btn_row = tk.Frame(dlg, bg="#ffffff")
        btn_row.pack(fill="x")

        def save_and_close():
            new_key = key_entry.get().strip()
            update_settings(
                api_key=new_key if new_key else None,
                model=model_var.get(),
            )
            set_autostart(auto_var.get())
            self._refresh_status_async()
            dlg.destroy()

        tk.Button(
            btn_row,
            text="Lưu cấu hình",
            font=("Segoe UI", 9, "bold"),
            bg="#0284c7",
            fg="#ffffff",
            relief="flat",
            padx=14,
            pady=6,
            command=save_and_close,
        ).pack(side="right")
        tk.Button(
            btn_row,
            text="Đóng",
            font=("Segoe UI", 9),
            bg="#e2e8f0",
            relief="flat",
            padx=12,
            pady=6,
            command=dlg.destroy,
        ).pack(side="right", padx=6)

    # ==================== ĐỒNG BỘ TRẠNG THÁI, HOTKEY & IPC ====================

    def _refresh_status_async(self) -> None:
        if self._closing:
            return

        def worker():
            try:
                r = httpx.get(f"{self.base_url}/api/dashboard", timeout=3.0)
                if r.status_code == 200:
                    data = r.json()
                    self.root.after(0, lambda: self._apply_dashboard_status(data))
            except Exception:
                pass

        threading.Thread(target=worker, daemon=True).start()
        # Tự động cập nhật huy hiệu cảnh báo mỗi 45 giây
        self.root.after(45000, self._refresh_status_async)

    def _apply_dashboard_status(self, data: dict[str, Any]) -> None:
        sum_data = data.get("summary") or {}
        mat = sum_data.get("materials") or {}
        slp = sum_data.get("slips") or {}
        stf = sum_data.get("staff") or {}
        ai = data.get("ai_status") or {}

        low_cnt = int(mat.get("low_stock_count") or 0)
        pend_cnt = int(slp.get("pending_count") or 0)
        new_badge = low_cnt
        if new_badge != self.badge_count:
            self.badge_count = new_badge
            self._redraw_bubble()

        self.has_api_key = bool(ai.get("has_api_key"))
        self.active_model = ai.get("model") or "gemini-4-hydrogen"
        if self.has_api_key:
            self.lbl_status.configure(text=f"● {self.active_model} sẵn sàng", fg="#4ade80")
        else:
            self.lbl_status.configure(text="● Tra cứu cục bộ (Bấm ⚙️ để nhập Gemini Key)", fg="#fcd34d")

        sku_txt = mat.get("total_sku", sum_data.get("total_sheets", 0))
        slp_txt = slp.get("total_slips", "--")
        act_stf = stf.get("active_on_shift", "--")
        tot_stf = stf.get("total_staff", "--")
        gs_cnt = sum_data.get("google_sheets_connected", 0)
        if gs_cnt > 0:
            self.lbl_kpi.configure(
                text=f"🌐 {gs_cnt} Sheets | 📦 {sku_txt} Lô tồn | ⚠️ {low_cnt} Block | 🧾 {slp_txt} GD | 👷 {act_stf}/{tot_stf} NV"
            )
        else:
            self.lbl_kpi.configure(
                text=f"📦 {sku_txt} Vật tư | ⚠️ {low_cnt} Cảnh báo | 🧾 {slp_txt} Phiếu ({pend_cnt} mở) | 👷 {act_stf}/{tot_stf} Trực"
            )

    def _start_global_hotkey_listener(self) -> None:
        """Lắng nghe phím tắt toàn cục Ctrl + Shift + K trên Windows."""

        def hotkey_loop():
            user32 = ctypes.windll.user32
            if not user32.RegisterHotKey(None, HOTKEY_ID, MOD_CONTROL | MOD_SHIFT, VK_K):
                return
            msg = wintypes.MSG()
            try:
                while not self._closing and user32.GetMessageW(ctypes.byref(msg), None, 0, 0) != 0:
                    if msg.message == WM_HOTKEY and msg.wParam == HOTKEY_ID:
                        self.root.after(0, self.show_bubble_and_popup)
                    user32.TranslateMessage(ctypes.byref(msg))
                    user32.DispatchMessageW(ctypes.byref(msg))
            finally:
                user32.UnregisterHotKey(None, HOTKEY_ID)

        threading.Thread(target=hotkey_loop, daemon=True).start()

    def _start_ipc_listener(self) -> None:
        """Nhận tín hiệu đánh thức khi người dùng nhấp đúp lại vào icon ứng dụng trên Desktop."""

        def udp_loop():
            sock = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
            try:
                sock.bind(("127.0.0.1", IPC_UDP_PORT))
                sock.settimeout(1.5)
                while not self._closing:
                    try:
                        data, _ = sock.recvfrom(256)
                        if data == b"SHOW_KHOAI":
                            self.root.after(0, self.show_bubble_and_popup)
                    except socket.timeout:
                        continue
                    except OSError:
                        break
            except OSError:
                pass
            finally:
                sock.close()

        threading.Thread(target=udp_loop, daemon=True).start()

    def quit_app(self) -> None:
        self._closing = True
        self._save_position()
        if self._mini_hwnd:
            try:
                import win32con
                import win32gui
                if win32gui.IsWindow(self._mini_hwnd):
                    win32gui.PostMessage(self._mini_hwnd, win32con.WM_CLOSE, 0, 0)
            except Exception:
                pass
        if self.tray_icon:
            try:
                self.tray_icon.stop()
            except Exception:
                pass
        self.root.quit()
        self.root.destroy()
        os._exit(0)

    def run(self) -> None:
        self.root.mainloop()


def launch_desktop_assistant() -> None:
    _setup_background_stdio()
    _enable_high_dpi()

    # Đảm bảo chỉ chạy duy nhất 1 tiến trình bong bóng trên màn hình (Single-Instance Mutex)
    mutex = ctypes.windll.kernel32.CreateMutexW(None, False, "Local\\KhoAI_Warehouse_Desktop_Assistant_v1")
    last_err = ctypes.windll.kernel32.GetLastError()
    if last_err == 183:  # ERROR_ALREADY_EXISTS
        # Gửi tín hiệu mở cửa sổ chat cho tiến trình đang chạy rồi thoát êm
        try:
            with socket.socket(socket.AF_INET, socket.SOCK_DGRAM) as s:
                s.sendto(b"SHOW_KHOAI", ("127.0.0.1", IPC_UDP_PORT))
        except Exception:
            pass
        return

    port, already_running = _find_or_pick_server_port(8000)
    if not already_running:
        from app.main import app as fastapi_app

        def run_server():
            config = uvicorn.Config(
                fastapi_app,
                host="0.0.0.0",
                port=port,
                log_level="warning",
                log_config=None,
            )
            server = uvicorn.Server(config)
            server.run()

        threading.Thread(target=run_server, daemon=True).start()
        # Chờ máy chủ FastAPI sẵn sàng tối đa 5 giây
        for _ in range(25):
            try:
                r = httpx.get(f"http://127.0.0.1:{port}/api/health", timeout=0.5)
                if r.status_code == 200:
                    break
            except Exception:
                time.sleep(0.2)

    gui = KhoAIDesktopApp(server_port=port)
    # Giữ tham chiếu mutex suốt vòng đời ứng dụng
    gui._mutex_ref = mutex  # type: ignore[attr-defined]
    gui.run()


if __name__ == "__main__":
    launch_desktop_assistant()
