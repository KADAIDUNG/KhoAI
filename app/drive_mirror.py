from __future__ import annotations

import base64
import datetime as dt
import json
import os
import shutil
import subprocess
import threading
from pathlib import Path
from typing import Any

from app.config import BASE_DIR, DATA_DIR, ensure_directories

DRIVE_MIRROR_CONFIG_PATH = DATA_DIR / "drive_mirror.json"
DRIVE_CACHE_DIR = DATA_DIR / "drive_cache"
DEFAULT_DRIVE_FOLDER_ID = "1_bCTYGesPqtE10zDbNAgW3E00-V-HS-s"
DEFAULT_DRIVE_FOLDER_URL = "https://drive.google.com/drive/folders/1_bCTYGesPqtE10zDbNAgW3E00-V-HS-s"
_NO_WINDOW = getattr(subprocess, "CREATE_NO_WINDOW", 0)

DEFAULT_MIRROR_MAP: list[dict[str, Any]] = [
    {
        "name": "HỒ SƠ NHÂN SỰ PHÒNG KHO",
        "lan_path": r"Z:\04-KHO\HỒ SƠ NHÂN SỰ PHÒNG KHO",
        "fallback_path": r"\\172.18.100.60\working ddcvt\04-KHO\HỒ SƠ NHÂN SỰ PHÒNG KHO",
        "enabled": True,
    },
    {
        "name": "DATA_BO_SUNG",
        "lan_path": r"Z:\04-KHO\KhoAI\DATA_BO_SUNG",
        "fallback_path": r"\\172.18.100.60\working ddcvt\04-KHO\KhoAI\DATA_BO_SUNG",
        "enabled": True,
    },
    {
        "name": "HỒ SƠ ISO",
        "lan_path": r"Z:\04-KHO\HỒ SƠ ISO",
        "fallback_path": r"\\172.18.100.60\working ddcvt\04-KHO\HỒ SƠ ISO",
        "enabled": True,
    },
    {
        "name": "02-Report",
        "lan_path": r"Z:\04-KHO\02-Report",
        "fallback_path": r"\\172.18.100.60\working ddcvt\04-KHO\02-Report",
        "enabled": True,
    },
    {
        "name": "CHỨNG TỪ NX DDCVT",
        "lan_path": r"Z:\04-KHO\CHỨNG TỪ NX DDCVT",
        "fallback_path": r"\\172.18.100.60\working ddcvt\04-KHO\CHỨNG TỪ NX DDCVT",
        "enabled": True,
    },
]


def detect_local_google_drive_root(folder_name: str = "KhoAI") -> Path | None:
    """Tự dò thư mục Google Drive for Desktop trên Windows (VD: G:\\My Drive\\KhoAI hoặc G:\\Drive của tôi\\KhoAI)."""
    sub_names = ("My Drive", "Drive của tôi", "Drive cua toi")
    for drive_letter in ("G", "H", "I", "F", "E", "D", "C"):
        root = Path(f"{drive_letter}:\\")
        if not root.exists():
            continue
        for sub in sub_names:
            cand = root / sub / folder_name
            if cand.exists() and cand.is_dir():
                return cand
    # Kiểm tra thêm trong thư mục người dùng (%USERPROFILE%\Google Drive\KhoAI)
    home_cand = Path.home() / "Google Drive" / folder_name
    if home_cand.exists() and home_cand.is_dir():
        return home_cand
    return None


class DriveMirrorEngine:
    """Đồng bộ gương 1 chiều (One-way Mirror: working LAN -> Google Drive KhoAI).

    - Thêm/sửa/xóa file trên ổ working -> tự phản ánh y hệt lên Google Drive.
    - KHÔNG BAO GIỜ ghi ngược từ Google Drive về ổ working (bảo vệ 100% file gốc công ty).
    - Hỗ trợ tự động cả Google Drive for Desktop (robocopy /MIR) lẫn rclone (rclone sync).
    """

    def __init__(self, config_path: Path = DRIVE_MIRROR_CONFIG_PATH) -> None:
        self.config_path = Path(config_path)
        self._lock = threading.RLock()
        self._last_result: dict[str, Any] = {
            "synced_at": "",
            "mode": "unconfigured",
            "ok": False,
            "folders": [],
        }

    def get_config(self) -> dict[str, Any]:
        ensure_directories()
        default_cfg: dict[str, Any] = {
            "enabled": True,
            "drive_folder_id": DEFAULT_DRIVE_FOLDER_ID,
            "drive_folder_url": DEFAULT_DRIVE_FOLDER_URL,
            "drive_folder_name": "KhoAI",
            "local_drive_path": "",
            "rclone_remote": "gdrive",
            "interval_minutes": 10,
            "folders": [dict(f) for f in DEFAULT_MIRROR_MAP],
        }
        if not self.config_path.exists():
            self.config_path.write_text(json.dumps(default_cfg, ensure_ascii=False, indent=2), encoding="utf-8")
            return default_cfg
        try:
            data = json.loads(self.config_path.read_text(encoding="utf-8"))
            if isinstance(data, dict):
                merged = dict(default_cfg)
                merged.update(data)
                return merged
        except Exception:
            pass
        return default_cfg

    def save_config(self, cfg: dict[str, Any]) -> dict[str, Any]:
        ensure_directories()
        with self._lock:
            self.config_path.write_text(json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8")
        return cfg

    def _resolve_target_drive_dir(self, cfg: dict[str, Any]) -> Path | None:
        custom = str(cfg.get("local_drive_path") or "").strip()
        if custom:
            p = Path(custom)
            if p.exists() and p.is_dir():
                return p
        return detect_local_google_drive_root(str(cfg.get("drive_folder_name") or "KhoAI"))

    @staticmethod
    def _find_rclone_exe() -> str | None:
        candidates = [
            BASE_DIR / "tools" / "rclone.exe",
            Path(r"\\172.18.100.60\working ddcvt\04-KHO\KhoAI\tools\rclone.exe"),
            Path.home() / ".gemini" / "antigravity" / "scratch" / "warehouse-ai-chatbot" / "tools" / "rclone.exe",
        ]
        for cand in candidates:
            try:
                if cand.exists():
                    return str(cand)
            except OSError:
                continue
        return shutil.which("rclone")

    def get_status(self) -> dict[str, Any]:
        cfg = self.get_config()
        drive_dir = self._resolve_target_drive_dir(cfg)
        rclone_exe = self._find_rclone_exe()
        has_rclone = bool(rclone_exe)
        mode = "drive_fs" if drive_dir else ("rclone" if has_rclone else "needs_setup")
        return {
            "enabled": bool(cfg.get("enabled", True)),
            "mode": mode,
            "drive_folder_id": cfg.get("drive_folder_id", DEFAULT_DRIVE_FOLDER_ID),
            "drive_folder_url": cfg.get("drive_folder_url", DEFAULT_DRIVE_FOLDER_URL),
            "detected_local_drive_path": str(drive_dir) if drive_dir else "",
            "has_rclone": has_rclone,
            "rclone_path": rclone_exe or "",
            "folders": cfg.get("folders", []),
            "last_result": dict(self._last_result),
        }

    def sync_now(self) -> dict[str, Any]:
        """Chạy đồng bộ gương 1 chiều từ ổ working -> Google Drive ngay lập tức (thêm/sửa/xóa 1 chiều, bỏ qua ~$*)."""
        with self._lock:
            cfg = self.get_config()
            now_str = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            if not cfg.get("enabled", True):
                return {"ok": False, "mode": "disabled", "synced_at": now_str, "message": "Đồng bộ Google Drive đang tắt."}

            drive_dir = self._resolve_target_drive_dir(cfg)
            rclone_exe = self._find_rclone_exe()
            has_rclone = bool(rclone_exe)
            results: list[dict[str, Any]] = []

            if drive_dir is not None:
                mode = "drive_fs"
                for item in cfg.get("folders", []):
                    if not item.get("enabled", True):
                        continue
                    fname = str(item.get("name") or "").strip()
                    src = Path(str(item.get("lan_path") or "").strip())
                    if not src.exists() and item.get("fallback_path"):
                        src = Path(str(item["fallback_path"]).strip())
                    if not fname or not src.exists():
                        results.append({"name": fname, "ok": False, "reason": "Không truy cập được thư mục nguồn LAN/ổ Z:."})
                        continue
                    dst = drive_dir / fname
                    dst.mkdir(parents=True, exist_ok=True)
                    # robocopy /MIR = gương 1 chiều (thêm/sửa/xóa khớp nguồn), /XF ~$* *.tmp = bỏ qua file tạm Excel/Word
                    cmd = [
                        "robocopy",
                        str(src),
                        str(dst),
                        "/MIR",
                        "/R:1",
                        "/W:1",
                        "/NFL",
                        "/NDL",
                        "/NP",
                        "/XF",
                        "~$*",
                        "*.tmp",
                        "Thumbs.db",
                        "desktop.ini",
                    ]
                    try:
                        proc = subprocess.run(
                            cmd,
                            capture_output=True,
                            text=True,
                            timeout=180,
                            creationflags=_NO_WINDOW,
                        )
                        # Robocopy exit codes 0..7 là thành công (0=không đổi, 1=đã copy, 2=đã xóa extra...)
                        ok = proc.returncode <= 7
                        results.append({"name": fname, "ok": ok, "returncode": proc.returncode, "target": str(dst)})
                    except Exception as exc:
                        results.append({"name": fname, "ok": False, "reason": str(exc)})
            elif has_rclone:
                mode = "rclone"
                remote = str(cfg.get("rclone_remote") or "gdrive").strip()
                folder_id = str(cfg.get("drive_folder_id") or DEFAULT_DRIVE_FOLDER_ID).strip()
                for item in cfg.get("folders", []):
                    if not item.get("enabled", True):
                        continue
                    fname = str(item.get("name") or "").strip()
                    src = Path(str(item.get("lan_path") or "").strip())
                    if not src.exists() and item.get("fallback_path"):
                        src = Path(str(item["fallback_path"]).strip())
                    if not fname or not src.exists():
                        results.append({"name": fname, "ok": False, "reason": "Không truy cập được thư mục nguồn LAN/ổ Z:."})
                        continue
                    cmd = [
                        rclone_exe or "rclone",
                        "sync",
                        str(src),
                        f"{remote}:{fname}",
                        f"--drive-root-folder-id={folder_id}",
                        "--create-empty-src-dirs",
                        "--exclude",
                        "~$*",
                        "--exclude",
                        "*.tmp",
                        "--exclude",
                        "Thumbs.db",
                    ]
                    try:
                        proc = subprocess.run(
                            cmd,
                            capture_output=True,
                            text=True,
                            timeout=300,
                            creationflags=_NO_WINDOW,
                        )
                        results.append({"name": fname, "ok": proc.returncode == 0, "returncode": proc.returncode})
                    except Exception as exc:
                        results.append({"name": fname, "ok": False, "reason": str(exc)})
            else:
                self._last_result = {
                    "synced_at": now_str,
                    "mode": "needs_setup",
                    "ok": False,
                    "folders": [],
                    "message": (
                        "Chưa phát hiện Google Drive for Desktop (ổ G:\\My Drive\\KhoAI) hoặc rclone trên máy PC này. "
                        "Hãy cài Google Drive for Desktop (đăng nhập tài khoản Google Drive chứa thư mục KhoAI) — "
                        "KhoAI sẽ tự động phát hiện và đồng bộ gương 1 chiều ngay lập tức!"
                    ),
                }
                return dict(self._last_result)

            overall_ok = bool(results) and all(r.get("ok") for r in results)
            self._last_result = {
                "synced_at": now_str,
                "mode": mode,
                "ok": overall_ok,
                "folders": results,
            }
            return dict(self._last_result)

    @staticmethod
    def _ensure_rclone_config_from_env() -> None:
        """Trên Cloud (Render/Railway/Docker): tự nạp ~/.config/rclone/rclone.conf từ biến môi trường RCLONE_CONF_B64 hoặc RCLONE_CONF_TEXT."""
        b64_val = os.getenv("RCLONE_CONF_B64", "").strip()
        raw_val = os.getenv("RCLONE_CONF_TEXT", "").strip()
        if not b64_val and not raw_val:
            return
        try:
            content = base64.b64decode(b64_val).decode("utf-8") if b64_val else raw_val
            if not content.strip():
                return
            cfg_dir = Path.home() / ".config" / "rclone"
            cfg_dir.mkdir(parents=True, exist_ok=True)
            cfg_file = cfg_dir / "rclone.conf"
            if not cfg_file.exists() or cfg_file.read_text(encoding="utf-8", errors="ignore") != content:
                cfg_file.write_text(content, encoding="utf-8")
        except Exception:
            pass

    def pull_from_drive_to_cache(self) -> dict[str, Any]:
        """Chế độ Cloud / Mobile Server: chỉ kéo 3 thư mục thiết yếu (DATA_BO_SUNG, HỒ SƠ ISO, HỒ SƠ NHÂN SỰ PHÒNG KHO) về data/drive_cache để nhẹ RAM/CPU trên Render."""
        with self._lock:
            self._ensure_rclone_config_from_env()
            cfg = self.get_config()
            now_str = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            rclone_exe = self._find_rclone_exe()
            if not rclone_exe:
                return {"ok": False, "synced_at": now_str, "reason": "rclone not available"}
            remote = str(cfg.get("rclone_remote") or "gdrive").strip()
            folder_id = str(cfg.get("drive_folder_id") or DEFAULT_DRIVE_FOLDER_ID).strip()
            DRIVE_CACHE_DIR.mkdir(parents=True, exist_ok=True)

            # Chỉ đồng bộ 3 thư mục thiết yếu cho Cloud/Mobile (Nhân sự/Vân tay/Kế hoạch tuần + DATA_BO_SUNG + HỒ SƠ ISO)
            cloud_targets = [
                ("DATA_BO_SUNG", True),
                ("HỒ SƠ ISO", False),
                ("HỒ SƠ NHÂN SỰ PHÒNG KHO", True),
            ]
            folder_results: list[dict[str, Any]] = []
            any_ok = False
            for fname, use_max_age in cloud_targets:
                dst_dir = DRIVE_CACHE_DIR / fname
                dst_dir.mkdir(parents=True, exist_ok=True)
                cmd = [
                    rclone_exe,
                    "sync",
                    f"{remote}:{fname}",
                    str(dst_dir),
                    f"--drive-root-folder-id={folder_id}",
                    "--exclude",
                    "~$*",
                    "--exclude",
                    "*.tmp",
                ]
                if use_max_age:
                    cmd.extend(["--max-age", "75d"])
                try:
                    proc = subprocess.run(
                        cmd,
                        capture_output=True,
                        text=True,
                        timeout=180,
                        creationflags=_NO_WINDOW,
                    )
                    ok = proc.returncode == 0
                    if ok:
                        any_ok = True
                    folder_results.append({"name": fname, "ok": ok, "returncode": proc.returncode})
                except Exception as exc:
                    folder_results.append({"name": fname, "ok": False, "reason": str(exc)})

            return {
                "ok": any_ok,
                "synced_at": now_str,
                "cache_dir": str(DRIVE_CACHE_DIR),
                "folders": folder_results,
            }
