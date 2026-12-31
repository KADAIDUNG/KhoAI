from __future__ import annotations

import json
import os
import shutil
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path
from typing import Any

import httpx

from app.config import APP_VERSION, BASE_DIR

GITHUB_REPO = os.getenv("KHOAI_GITHUB_REPO", "KADAIDUNG/KhoAI").strip() or "KADAIDUNG/KhoAI"
DEFAULT_RELEASES_DIR = Path(r"\\172.18.100.60\working ddcvt\04-KHO\KhoAI\releases")


def get_releases_dir() -> Path:
    custom = os.getenv("KHOAI_UPDATE_DIR", "").strip()
    return Path(custom) if custom else DEFAULT_RELEASES_DIR


def _parse_ver(v: str) -> tuple[int, ...]:
    parts: list[int] = []
    for tok in str(v or "0").strip().lstrip("vV").split("."):
        digits = "".join(ch for ch in tok if ch.isdigit())
        parts.append(int(digits) if digits else 0)
    return tuple(parts) or (0,)


def _check_github_release() -> dict[str, Any] | None:
    """Ưu tiên 1: kiểm tra GitHub Releases API (https://api.github.com/repos/<repo>/releases/latest)."""
    url = f"https://api.github.com/repos/{GITHUB_REPO}/releases/latest"
    try:
        r = httpx.get(url, headers={"Accept": "application/vnd.github+json", "User-Agent": "KhoAI-Updater"}, timeout=8.0, follow_redirects=True)
        if r.status_code != 200:
            return None
        data = r.json()
        latest = str(data.get("tag_name") or data.get("name") or "").strip().lstrip("vV")
        assets = data.get("assets") or []
        zip_asset = next((a for a in assets if str(a.get("name", "")).lower().endswith(".zip")), None)
        if not latest or not zip_asset:
            return None
        return {
            "latest_version": latest,
            "notes": str(data.get("body") or "").strip(),
            "zip_path": str(zip_asset.get("browser_download_url") or ""),
            "source": f"GitHub Releases ({GITHUB_REPO})",
        }
    except Exception:
        return None


def _check_github_branch() -> dict[str, Any] | None:
    """Ưu tiên 2: kiểm tra releases/version.json trực tiếp trên nhánh main của GitHub."""
    raw_base = f"https://raw.githubusercontent.com/{GITHUB_REPO}/main/releases"
    try:
        r = httpx.get(f"{raw_base}/version.json", headers={"User-Agent": "KhoAI-Updater"}, timeout=8.0, follow_redirects=True)
        if r.status_code != 200:
            return None
        data = r.json()
        latest = str(data.get("version") or "").strip().lstrip("vV")
        zip_name = str(data.get("zip") or "KhoAI_Portable.zip").strip()
        if not latest:
            return None
        return {
            "latest_version": latest,
            "notes": str(data.get("notes") or "").strip(),
            "zip_path": f"{raw_base}/{zip_name}",
            "source": f"GitHub ({GITHUB_REPO})",
        }
    except Exception:
        return None


def _check_lan_folder() -> dict[str, Any] | None:
    """Dự phòng: kiểm tra thư mục chung LAN 172.18.100.60."""
    rel_dir = get_releases_dir()
    ver_file = rel_dir / "version.json"
    try:
        if not ver_file.exists():
            return None
        data = json.loads(ver_file.read_text(encoding="utf-8-sig"))
        latest = str(data.get("version") or "").strip().lstrip("vV")
        zip_name = str(data.get("zip") or "KhoAI_Portable.zip").strip()
        zip_path = rel_dir / zip_name
        if not latest or not zip_path.exists():
            return None
        return {
            "latest_version": latest,
            "notes": str(data.get("notes") or "").strip(),
            "zip_path": str(zip_path),
            "source": f"LAN ({rel_dir})",
        }
    except Exception:
        return None


def check_for_update() -> dict[str, Any]:
    """Kiểm tra bản cập nhật mới từ GitHub (Releases -> main/releases) hoặc ổ mạng chung LAN."""
    info: dict[str, Any] = {
        "current_version": APP_VERSION,
        "available": False,
        "latest_version": APP_VERSION,
        "notes": "",
        "zip_path": "",
        "releases_dir": f"https://github.com/{GITHUB_REPO}",
        "source": "",
        "error": "",
    }
    try:
        lan_found = _check_lan_folder()
        gh_found = _check_github_release() or _check_github_branch()
        # Ưu tiên ổ mạng chung LAN 172.18.100.60 (copy 48MB mất <1 giây, không bị treo/0-byte như tải GitHub qua mạng công ty)
        # nếu LAN có phiên bản bằng hoặc mới hơn GitHub.
        if lan_found and gh_found:
            found = lan_found if _parse_ver(lan_found["latest_version"]) >= _parse_ver(gh_found["latest_version"]) else gh_found
        else:
            found = lan_found or gh_found
        if not found:
            return info
        info["latest_version"] = found["latest_version"]
        info["notes"] = found["notes"]
        info["zip_path"] = found["zip_path"]
        info["source"] = found["source"]
        if _parse_ver(found["latest_version"]) > _parse_ver(APP_VERSION) and found["zip_path"]:
            info["available"] = True
        return info
    except Exception as exc:
        info["error"] = str(exc)
        return info


def stage_and_launch_updater(zip_path_or_url: str) -> tuple[bool, str]:
    """Tải gói cập nhật (từ GitHub URL hoặc đường dẫn LAN), giải nén và chạy script tự cập nhật + khởi động lại KhoAI.exe."""
    if not getattr(sys, "frozen", False):
        return False, "Chế độ mã nguồn (dev) không tự ghi đè .exe. Hãy dùng bản KhoAI.exe để tự cập nhật."

    work_dir = Path(tempfile.gettempdir()) / "KhoAI_AutoUpdate"
    try:
        if work_dir.exists():
            shutil.rmtree(work_dir, ignore_errors=True)
        work_dir.mkdir(parents=True, exist_ok=True)
        local_zip = work_dir / "KhoAI_Portable.zip"

        if zip_path_or_url.lower().startswith(("http://", "https://")):
            try:
                with httpx.stream("GET", zip_path_or_url, headers={"User-Agent": "KhoAI-Updater"}, timeout=180.0, follow_redirects=True) as resp:
                    resp.raise_for_status()
                    with local_zip.open("wb") as f:
                        for chunk in resp.iter_bytes(chunk_size=1024 * 256):
                            f.write(chunk)
            except Exception:
                local_zip.unlink(missing_ok=True)
            # Nếu tải từ GitHub bị đứt/0 byte -> tự động lấy bản dự phòng trên ổ mạng LAN 172.18.100.60 (<1 giây)
            if not local_zip.exists() or local_zip.stat().st_size < 1024 * 1024:
                lan_zip = get_releases_dir() / "KhoAI_Portable.zip"
                if lan_zip.exists() and lan_zip.stat().st_size >= 1024 * 1024:
                    shutil.copy2(lan_zip, local_zip)
                else:
                    return False, "Tải gói cập nhật từ GitHub bị gián đoạn (file rỗng). Vui lòng thử lại hoặc kết nối mạng LAN 172.18.100.60."
        else:
            src_zip = Path(zip_path_or_url)
            if not src_zip.exists():
                return False, f"Không tìm thấy gói cập nhật: {src_zip}"
            shutil.copy2(src_zip, local_zip)

        extract_dir = work_dir / "extracted"
        with zipfile.ZipFile(local_zip, "r") as zf:
            zf.extractall(extract_dir)

        payload_dir = extract_dir / "KhoAI"
        if not (payload_dir / "KhoAI.exe").exists():
            payload_dir = extract_dir
        if not (payload_dir / "KhoAI.exe").exists():
            return False, "Gói cập nhật không hợp lệ (thiếu KhoAI.exe)."

        target_dir = BASE_DIR
        target_exe = Path(sys.executable).resolve()
        bat_path = work_dir / "apply_update.bat"

        # Robocopy giữ nguyên thư mục data\ và file .env của máy người dùng
        bat_content = f"""@echo off
chcp 65001 >nul
timeout /t 2 /nobreak >nul
taskkill /F /IM "{target_exe.name}" >nul 2>&1
timeout /t 1 /nobreak >nul
robocopy "{payload_dir}" "{target_dir}" /E /XD data /XF .env /R:3 /W:1 >nul
start "" "{target_exe}"
timeout /t 2 /nobreak >nul
rmdir /S /Q "{work_dir}" >nul 2>&1
"""
        bat_path.write_text(bat_content, encoding="utf-8")

        subprocess.Popen(
            ["cmd.exe", "/c", str(bat_path)],
            creationflags=subprocess.DETACHED_PROCESS | subprocess.CREATE_NEW_PROCESS_GROUP | 0x08000000,
        )
        return True, "Đang tiến hành cập nhật và khởi động lại KhoAI..."
    except Exception as exc:
        return False, f"Lỗi khi tải/cập nhật: {exc}"
