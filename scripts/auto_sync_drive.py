"""KhoAI Background Smart Sync (Z:\\04-KHO -> Google Drive & AI_CloudCache).

Runs every 1 minute via Windows Task Scheduler (silently via pythonw.exe):
- Scans file (path, mtime, size) across the 5 enabled LAN folders (~0.2s).
- If NOTHING changed since the last successful sync -> exits immediately (0 CPU/network).
- If ANY file was added, modified (Saved), or deleted -> syncs SQLite, mirrors to
  Google Drive via rclone/DriveFS, and pushes AI_CloudCache for Render/Mobile.
- Uses a lockfile to prevent overlapping runs.
"""
from __future__ import annotations

import datetime as dt
import hashlib
import json
import os
import sys
import time
from pathlib import Path

ROOT_DIR = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT_DIR))
os.chdir(str(ROOT_DIR))

from app.config import DATA_DIR, ensure_directories  # noqa: E402
from app.drive_mirror import DriveMirrorEngine  # noqa: E402

STATE_PATH = DATA_DIR / "auto_sync_state.json"
LOCK_PATH = DATA_DIR / "auto_sync_drive.lock"
LOG_PATH = DATA_DIR / "auto_sync_drive.log"

SKIP_PREFIXES = ("~$", ".")
SKIP_NAMES = {"thumbs.db", "desktop.ini"}
SKIP_SUFFIXES = (".tmp", ".bak", ".lock")


def _log(msg: str) -> None:
    try:
        ensure_directories()
        ts = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        line = f"[{ts}] {msg}\n"
        # Keep log file under ~200 KB
        if LOG_PATH.exists() and LOG_PATH.stat().st_size > 200_000:
            old = LOG_PATH.read_text(encoding="utf-8", errors="ignore").splitlines()[-200:]
            LOG_PATH.write_text("\n".join(old) + "\n", encoding="utf-8")
        with LOG_PATH.open("a", encoding="utf-8") as f:
            f.write(line)
    except Exception:
        pass


def _acquire_lock() -> bool:
    ensure_directories()
    if LOCK_PATH.exists():
        try:
            age = time.time() - LOCK_PATH.stat().st_mtime
            if age < 600:  # Another sync is still running (< 10 min)
                return False
        except Exception:
            pass
    try:
        LOCK_PATH.write_text(f"{os.getpid()}|{time.time()}", encoding="utf-8")
        return True
    except Exception:
        return False


def _release_lock() -> None:
    try:
        if LOCK_PATH.exists():
            LOCK_PATH.unlink()
    except Exception:
        pass


def _compute_lan_fingerprint(dm: DriveMirrorEngine) -> tuple[str, int]:
    cfg = dm.get_config()
    if not cfg.get("enabled", True):
        return ("disabled", 0)

    entries: list[str] = []
    for item in cfg.get("folders", []):
        if not item.get("enabled", True):
            continue
        fname = str(item.get("name") or "").strip()
        src = Path(str(item.get("lan_path") or "").strip())
        if not src.exists() and item.get("fallback_path"):
            src = Path(str(item["fallback_path"]).strip())
        if not src.exists():
            continue
        for root, dirs, files in os.walk(src):
            dirs[:] = [d for d in dirs if not d.startswith(".")]
            for fn in files:
                low = fn.lower()
                if fn.startswith(SKIP_PREFIXES) or low in SKIP_NAMES or low.endswith(SKIP_SUFFIXES):
                    continue
                fp = Path(root) / fn
                try:
                    st = fp.stat()
                    rel = os.path.relpath(fp, src)
                    entries.append(f"{fname}/{rel}|{int(st.st_mtime)}|{st.st_size}")
                except Exception:
                    continue

    if not entries:
        return ("offline", 0)

    entries.sort()
    digest = hashlib.sha256("\n".join(entries).encode("utf-8")).hexdigest()
    return (digest, len(entries))


def _load_last_sig() -> str:
    try:
        if STATE_PATH.exists():
            data = json.loads(STATE_PATH.read_text(encoding="utf-8"))
            return str(data.get("signature") or "")
    except Exception:
        pass
    return ""


def _save_state(sig: str, file_count: int, detail: str) -> None:
    try:
        STATE_PATH.write_text(
            json.dumps(
                {
                    "signature": sig,
                    "file_count": file_count,
                    "synced_at": dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                    "detail": detail,
                },
                ensure_ascii=False,
                indent=2,
            ),
            encoding="utf-8",
        )
    except Exception:
        pass


def main() -> int:
    force = "--force" in sys.argv
    if not _acquire_lock():
        return 0
    try:
        dm = DriveMirrorEngine()
        sig, count = _compute_lan_fingerprint(dm)
        if sig in ("disabled", "offline"):
            return 0
        last_sig = _load_last_sig()
        if not force and sig == last_sig:
            # Nothing changed -> instant silent exit (~0.2s)
            return 0

        _log(f"Change detected ({count} files, sig={sig[:12]}). Starting sync...")
        from app.data_engine import WarehouseDataEngine
        from app.sop_engine import SopKnowledgeEngine
        from app.cloud_lan_bridge import push_lan_snapshot_to_cloud

        de = WarehouseDataEngine()
        sop = SopKnowledgeEngine()

        de.sync_lan_folders(False)
        sop.reload_if_changed()
        dm_res = dm.sync_now()
        cc_res = push_lan_snapshot_to_cloud(de, sop, False)

        dm_ok = bool(dm_res.get("ok"))
        cc_ok = bool(cc_res.get("ok"))
        detail = f"drive_ok={dm_ok} cloud_ok={cc_ok} files={count}"
        _log(f"Sync finished: {detail}")
        if dm_ok:
            _save_state(sig, count, detail)
        return 0 if dm_ok else 1
    except Exception as exc:
        _log(f"Sync error: {exc}")
        return 1
    finally:
        _release_lock()


if __name__ == "__main__":
    raise SystemExit(main())
