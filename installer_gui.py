from __future__ import annotations

import os
import shutil
import subprocess
import sys
import tempfile
import threading
import tkinter as tk
import urllib.request
import zipfile
from pathlib import Path
from tkinter import messagebox, ttk

GITHUB_ZIP_URL = "https://raw.githubusercontent.com/KADAIDUNG/KhoAI/main/releases/KhoAI_Portable.zip"
LAN_ZIP_PATH = Path(r"\\172.18.100.60\working ddcvt\04-KHO\KhoAI\releases\KhoAI_Portable.zip")
INSTALL_DIR = Path(os.environ.get("LOCALAPPDATA", str(Path.home()))) / "KhoAI"


def _find_local_zip() -> Path | None:
    exe_dir = Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parent
    for cand in (exe_dir / "KhoAI_Portable.zip", exe_dir / "releases" / "KhoAI_Portable.zip", LAN_ZIP_PATH):
        try:
            if cand.exists() and cand.stat().st_size > 1_000_000:
                return cand
        except Exception:
            continue
    return None


def _kill_running_khoai() -> None:
    try:
        subprocess.run(
            ["taskkill", "/F", "/IM", "KhoAI.exe"],
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            creationflags=0x08000000,
            timeout=5,
        )
    except Exception:
        pass


def _create_shortcut(target_exe: Path, shortcut_path: Path, icon_path: Path) -> None:
    ps = (
        f"$ws = New-Object -ComObject WScript.Shell; "
        f"$s = $ws.CreateShortcut('{shortcut_path}'); "
        f"$s.TargetPath = '{target_exe}'; "
        f"$s.WorkingDirectory = '{target_exe.parent}'; "
        f"$s.IconLocation = '{icon_path}'; "
        f"$s.Description = 'KhoAI - Tro ly AI Bo Phan Kho'; "
        f"$s.Save()"
    )
    subprocess.run(
        ["powershell", "-NoProfile", "-WindowStyle", "Hidden", "-Command", ps],
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
        creationflags=0x08000000,
        timeout=15,
    )


class InstallerApp:
    def __init__(self) -> None:
        self.root = tk.Tk()
        self.root.title("Cài đặt KhoAI — Trợ Lý AI Bộ Phận Kho")
        self.root.geometry("460x210")
        self.root.resizable(False, False)
        self.root.configure(bg="#f8fafc")

        # Căn giữa màn hình
        self.root.update_idletasks()
        x = (self.root.winfo_screenwidth() - 460) // 2
        y = (self.root.winfo_screenheight() - 210) // 2
        self.root.geometry(f"460x210+{x}+{y}")

        tk.Label(
            self.root,
            text="🤖 Cài đặt KhoAI — Trợ Lý AI Bộ Phận Kho",
            font=("Segoe UI", 13, "bold"),
            bg="#f8fafc",
            fg="#1e293b",
        ).pack(pady=(22, 6))

        self.status_var = tk.StringVar(value="Đang chuẩn bị cài đặt KhoAI vào máy...")
        tk.Label(
            self.root,
            textvariable=self.status_var,
            font=("Segoe UI", 9.5),
            bg="#f8fafc",
            fg="#475569",
            wraplength=420,
        ).pack(pady=(4, 14))

        self.progress = ttk.Progressbar(self.root, length=390, mode="determinate", maximum=100)
        self.progress.pack(pady=(0, 12))

        self.detail_var = tk.StringVar(value=f"Thư mục cài đặt: {INSTALL_DIR}")
        tk.Label(
            self.root,
            textvariable=self.detail_var,
            font=("Segoe UI", 8.5),
            bg="#f8fafc",
            fg="#64748b",
        ).pack()

        threading.Thread(target=self._run_install, daemon=True).start()

    def _set_ui(self, status: str, pct: int | None = None, detail: str | None = None) -> None:
        def _upd():
            self.status_var.set(status)
            if pct is not None:
                self.progress["value"] = pct
            if detail is not None:
                self.detail_var.set(detail)
        self.root.after(0, _upd)

    def _run_install(self) -> None:
        tmp_dir = Path(tempfile.mkdtemp(prefix="khoai_setup_"))
        try:
            self._set_ui("Đang đóng phiên bản KhoAI cũ (nếu có)...", 8)
            _kill_running_khoai()

            local_zip = _find_local_zip()
            zip_file = tmp_dir / "KhoAI_Portable.zip"
            if local_zip is not None:
                self._set_ui(f"Tìm thấy gói cài đặt nội bộ — đang sao chép...", 20, str(local_zip))
                shutil.copy2(local_zip, zip_file)
                self._set_ui("Đã sao chép xong gói cài đặt!", 45)
            else:
                self._set_ui("Đang tải gói KhoAI mới nhất từ GitHub...", 15, GITHUB_ZIP_URL)
                def _reporthook(block_num: int, block_size: int, total_size: int) -> None:
                    if total_size > 0:
                        dl_pct = min(100, int(block_num * block_size * 100 / total_size))
                        self._set_ui(
                            f"Đang tải KhoAI từ GitHub... ({dl_pct}%)",
                            15 + int(dl_pct * 0.35),
                            f"{(block_num * block_size)/(1024*1024):.1f} / {total_size/(1024*1024):.1f} MB",
                        )
                urllib.request.urlretrieve(GITHUB_ZIP_URL, zip_file, reporthook=_reporthook)

            # Bảo toàn file cấu hình cá nhân nếu cài đè lên bản cũ
            backup_dir = tmp_dir / "backup"
            backup_dir.mkdir(exist_ok=True)
            preserved = [".env", "data/ai_memory.json", "data/sap_config.json", "data/bubble_position.json"]
            for rel in preserved:
                src_p = INSTALL_DIR / rel
                if src_p.exists():
                    dst_p = backup_dir / rel
                    dst_p.parent.mkdir(parents=True, exist_ok=True)
                    shutil.copy2(src_p, dst_p)

            self._set_ui("Đang giải nén KhoAI vào máy...", 55, str(INSTALL_DIR))
            extract_dir = tmp_dir / "extracted"
            with zipfile.ZipFile(zip_file, "r") as zf:
                zf.extractall(extract_dir)

            src_root = extract_dir / "KhoAI" if (extract_dir / "KhoAI").exists() else extract_dir
            INSTALL_DIR.mkdir(parents=True, exist_ok=True)
            self._set_ui("Đang cài đặt tệp chương trình...", 75)
            shutil.copytree(src_root, INSTALL_DIR, dirs_exist_ok=True)

            # Khôi phục cấu hình cá nhân
            for rel in preserved:
                b_p = backup_dir / rel
                if b_p.exists():
                    dst_p = INSTALL_DIR / rel
                    dst_p.parent.mkdir(parents=True, exist_ok=True)
                    shutil.copy2(b_p, dst_p)

            self._set_ui("Đang tạo biểu tượng Desktop & tự khởi động cùng Windows...", 90)
            exe_path = INSTALL_DIR / "KhoAI.exe"
            ico_path = INSTALL_DIR / "assets" / "khoai.ico"
            desktop = Path.home() / "Desktop"
            if desktop.exists():
                _create_shortcut(exe_path, desktop / "KhoAI.lnk", ico_path)
            startup = Path(os.environ.get("APPDATA", "")) / "Microsoft" / "Windows" / "Start Menu" / "Programs" / "Startup"
            if startup.exists():
                _create_shortcut(exe_path, startup / "KhoAI.lnk", ico_path)

            self._set_ui("Cài đặt hoàn tất! Đang mở KhoAI...", 100, "Bong bóng KhoAI sẽ xuất hiện ở góc màn hình.")
            subprocess.Popen([str(exe_path)], cwd=str(INSTALL_DIR))

            def _finish():
                messagebox.showinfo(
                    "Cài đặt thành công",
                    f"Đã cài đặt KhoAI thành công vào:\n{INSTALL_DIR}\n\n"
                    "• Biểu tượng 'KhoAI' đã được tạo trên màn hình Desktop.\n"
                    "• Ứng dụng tự khởi động cùng Windows và đang mở sẵn bong bóng chat!",
                )
                self.root.destroy()

            self.root.after(800, _finish)
        except Exception as exc:
            err_txt = str(exc)
            def _fail():
                messagebox.showerror("Lỗi cài đặt KhoAI", f"Không thể hoàn tất cài đặt:\n{err_txt}")
                self.root.destroy()
            self.root.after(0, _fail)
        finally:
            shutil.rmtree(tmp_dir, ignore_errors=True)

    def run(self) -> None:
        self.root.mainloop()


if __name__ == "__main__":
    InstallerApp().run()
