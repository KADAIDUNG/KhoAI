from __future__ import annotations

import sys
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent
if str(BASE_DIR) not in sys.path:
    sys.path.insert(0, str(BASE_DIR))

from app.desktop_bubble import launch_desktop_assistant  # noqa: E402

if __name__ == "__main__":
    if "--install" in sys.argv:
        from app.windows_startup import create_desktop_and_startmenu_shortcuts, set_autostart
        create_desktop_and_startmenu_shortcuts()
        set_autostart(True)
    if "--no-launch" not in sys.argv:
        launch_desktop_assistant()
