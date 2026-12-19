from __future__ import annotations

import base64
import ctypes
import datetime as dt
import json
import os
import re
import subprocess
import sys
import threading
import time
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Any

if sys.platform == "win32":
    import winreg
    try:
        import pythoncom  # type: ignore
        import win32com.client  # type: ignore
        import win32crypt  # type: ignore
    except ImportError:
        pythoncom = None  # type: ignore[assignment]
        win32com = None  # type: ignore[assignment]
        win32crypt = None  # type: ignore[assignment]
else:
    winreg = None  # type: ignore[assignment]
    pythoncom = None  # type: ignore[assignment]
    win32com = None  # type: ignore[assignment]
    win32crypt = None  # type: ignore[assignment]

from app.config import DATA_DIR, ensure_directories
from app.text_utils import strip_accents

SAP_CONFIG_PATH = DATA_DIR / "sap_config.json"

SAP_LOGON_CANDIDATES = [
    Path(r"C:\Program Files\SAP\FrontEnd\SAPgui\saplogon.exe"),
    Path(r"C:\Program Files (x86)\SAP\FrontEnd\SAPgui\saplogon.exe"),
    Path(r"C:\Program Files\SAP\FrontEnd\SAPgui\saplgpad.exe"),
    Path(r"C:\Program Files (x86)\SAP\FrontEnd\SAPgui\saplgpad.exe"),
]

# Danh mục các T-Code TRA CỨU / XEM BÁO CÁO KHO an toàn (Read-Only)
DEFAULT_ALLOWED_TCODES: dict[str, str] = {
    "ZMM07": "Báo cáo truy xuất vật tư / nhập xuất tồn kho tùy chỉnh (ZMM07)",
    "MB51": "Danh sách chứng từ nhập/xuất vật tư theo ngày (Material Document List)",
    "MB52": "Báo cáo tồn kho vật tư theo Plant, Kho (SLoc) và Số Lô",
    "MMBE": "Tổng quan tồn kho chi tiết theo từng mã vật tư (Stock Overview)",
    "MB5B": "Báo cáo Nhập - Xuất - Tồn theo kỳ hạch toán (Stocks for Posting Date)",
    "MB25": "Danh sách phiếu yêu cầu lĩnh/giữ vật tư (Reservation List)",
    "MB24": "Danh sách Reservation tra theo mã vật tư",
    "ME2N": "Danh sách Đơn mua hàng (PO) theo số chứng từ PO",
    "ME2M": "Danh sách Đơn mua hàng (PO) theo mã vật tư sắp về kho",
    "ME2L": "Danh sách Đơn mua hàng (PO) theo Nhà cung cấp",
    "ME5A": "Danh sách Yêu cầu mua hàng (Purchase Requisitions - PR)",
    "VL06O": "Theo dõi danh sách phiếu giao hàng xuất kho (Outbound Delivery Monitor)",
    "VL06I": "Theo dõi danh sách phiếu giao hàng nhập kho (Inbound Delivery Monitor)",
    "LX02": "Báo cáo tồn kho chi tiết theo vị trí ô kệ Bin (WM Stock List)",
    "LS24": "Tra cứu vị trí kệ Bin của một mã vật tư (WM Display Quants for Material)",
    "LS26": "Tổng quan tồn kho WM theo mã vật tư",
    "MM60": "Danh mục vật tư & đơn giá chuẩn (Materials List)",
    "MC.9": "Phân tích tồn kho vật tư (INVCO Material Analysis)",
    "MM03": "Xem thông tin gốc của 1 mã vật tư (Display Material Master)",
    "MB03": "Xem chi tiết 1 phiếu chứng từ vật tư (Display Material Document)",
    "ME23N": "Xem chi tiết 1 đơn mua hàng (Display Purchase Order)",
    "VL03N": "Xem chi tiết 1 phiếu giao hàng (Display Outbound/Inbound Delivery)",
    "MB23": "Xem chi tiết 1 phiếu yêu cầu vật tư (Display Reservation)",
}

# Các T-Code GHI / SỬA / HỦY / QUẢN TRỊ bị khóa cứng tuyệt đối để bảo vệ dữ liệu SAP thật
HARD_BLOCKED_TCODES: set[str] = {
    "MIGO", "MB1A", "MB1B", "MB1C", "MB11", "MB01", "MB02", "MB0A", "MBST",
    "VL01N", "VL02N", "VL09", "ME21N", "ME22N", "ME51N", "ME52N",
    "MM01", "MM02", "MM06", "MI01", "MI02", "MI04", "MI07", "MI08", "MI10",
    "LT01", "LT03", "LT04", "LT06", "LT10", "LT12", "LT15",
    "SE38", "SA38", "SE16", "SE16N", "SM30", "SU01", "PFCG", "STMS", "SPRO",
}


# ==================== MÃ HÓA MẬT KHẨU CỤC BỘ BẰNG WINDOWS DPAPI ====================


def _encrypt_dpapi(plain_text: str) -> str:
    if not plain_text:
        return ""
    if win32crypt is None:
        return base64.b64encode(plain_text.encode("utf-8")).decode("ascii")
    raw = plain_text.encode("utf-8")
    encrypted_bytes = win32crypt.CryptProtectData(raw, "KhoAI_SAP_Credential", None, None, None, 0)
    return base64.b64encode(encrypted_bytes).decode("ascii")


def _decrypt_dpapi(cipher_b64: str) -> str:
    if not cipher_b64:
        return ""
    try:
        enc = base64.b64decode(cipher_b64.encode("ascii"))
        if win32crypt is None:
            return enc.decode("utf-8", errors="ignore")
        _, dec_bytes = win32crypt.CryptUnprotectData(enc, None, None, None, 0)
        return dec_bytes.decode("utf-8")
    except Exception:
        return ""


def find_saplogon_exe() -> Path | None:
    for p in SAP_LOGON_CANDIDATES:
        if p.exists():
            return p
    return None


def list_open_sap_session_windows() -> list[tuple[int, str]]:
    """Kiểm tra các cửa sổ phiên SAP đã đăng nhập trên Windows Desktop (Class: SAP_FRONTEND_SESSION)."""
    if sys.platform != "win32" or not hasattr(ctypes, "windll"):
        return []
    u32 = ctypes.windll.user32
    found: list[tuple[int, str]] = []

    @ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p)
    def _enum_cb(hwnd, _lparam):
        if u32.IsWindowVisible(hwnd):
            cls_buf = ctypes.create_unicode_buffer(128)
            u32.GetClassNameW(hwnd, cls_buf, 128)
            if cls_buf.value == "SAP_FRONTEND_SESSION":
                title_buf = ctypes.create_unicode_buffer(256)
                u32.GetWindowTextW(hwnd, title_buf, 256)
                found.append((int(hwnd), title_buf.value))
        return True

    try:
        u32.EnumWindows(_enum_cb, 0)
    except Exception:
        pass
    return found


def discover_sap_connections() -> list[dict[str, str]]:
    """Tự động đọc danh sách hệ thống SAP đã cấu hình trong SAPUILandscape.xml của máy."""
    appdata = os.getenv("APPDATA", "")
    candidates = []
    if appdata:
        sap_common = Path(appdata) / "SAP" / "Common"
        candidates.extend([
            sap_common / "SAPUILandscape.xml",
            sap_common / "SAPUILandscapeGlobal.xml",
        ])

    systems: list[dict[str, str]] = []
    seen_names: set[str] = set()

    for xml_file in candidates:
        if not xml_file.exists():
            continue
        try:
            tree = ET.parse(str(xml_file))
            root = tree.getroot()
            for svc in root.iter("Service"):
                svc_type = svc.attrib.get("type", "SAPGUI")
                if svc_type.upper() != "SAPGUI":
                    continue
                name = (svc.attrib.get("name") or "").strip()
                if not name or name in seen_names:
                    continue
                seen_names.add(name)
                systems.append({
                    "name": name,
                    "system_id": svc.attrib.get("systemid", ""),
                    "server": svc.attrib.get("server", ""),
                    "sncop": svc.attrib.get("sncop", ""),
                })
        except Exception:
            continue

    return systems


def enable_client_scripting_silent() -> bool:
    """Bật quyền UserScripting ở phía máy trạm (HKCU) và tắt hộp thoại hỏi xác nhận lặp lại khi AI kết nối."""
    if winreg is None:
        return False
    reg_path = r"Software\SAP\SAPGUI Front\SAP Frontend Server\Security"
    try:
        with winreg.CreateKeyEx(winreg.HKEY_CURRENT_USER, reg_path, 0, winreg.KEY_SET_VALUE) as key:
            winreg.SetValueEx(key, "UserScripting", 0, winreg.REG_DWORD, 1)
            winreg.SetValueEx(key, "WarnOnAttach", 0, winreg.REG_DWORD, 0)
            winreg.SetValueEx(key, "WarnOnConnection", 0, winreg.REG_DWORD, 0)
        return True
    except OSError:
        return False


def get_client_scripting_status() -> dict[str, Any]:
    if winreg is None:
        return {"user_scripting_enabled": False, "warn_on_attach": False}
    reg_path = r"Software\SAP\SAPGUI Front\SAP Frontend Server\Security"
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, reg_path, 0, winreg.KEY_READ) as key:
            user_scripting, _ = winreg.QueryValueEx(key, "UserScripting")
            warn_attach = 1
            try:
                warn_attach, _ = winreg.QueryValueEx(key, "WarnOnAttach")
            except FileNotFoundError:
                pass
            return {
                "user_scripting_enabled": bool(user_scripting == 1),
                "warn_on_attach": bool(warn_attach == 1),
            }
    except OSError:
        return {"user_scripting_enabled": True, "warn_on_attach": False}


# ==================== QUẢN LÝ CẤU HÌNH SAP ====================


def load_sap_config(include_decrypted_password: bool = False) -> dict[str, Any]:
    ensure_directories()
    default_cfg: dict[str, Any] = {
        "enabled": True,
        "auto_login": True,
        "connection_name": "PRD 800",
        "client": "800",
        "username": "VTMM-KHO",
        "password_dpapi": "",
        "language": "EN",
        "default_plant": "1000, 1009, 1100, 1109, 1200, 1300, 1400, 1409",
        "default_sloc": "3005, 3105, 3205, 3305, 3505, 3605, 3705, 3805, 3905",
        "date_format": "DD.MM.YYYY",
        "extra_allowed_tcodes": ["ZMM07"],
    }
    if SAP_CONFIG_PATH.exists():
        try:
            saved = json.loads(SAP_CONFIG_PATH.read_text(encoding="utf-8"))
            default_cfg.update(saved)
        except Exception:
            pass

    # Tự động gợi ý connection đầu tiên nếu máy chỉ có 1 connection SAP
    discovered = discover_sap_connections()
    if not default_cfg["connection_name"] and len(discovered) == 1:
        default_cfg["connection_name"] = discovered[0]["name"]

    plain_pwd = _decrypt_dpapi(default_cfg.get("password_dpapi", ""))
    out = {
        **default_cfg,
        "has_password": bool(plain_pwd),
        "saplogon_installed": find_saplogon_exe() is not None,
        "saplogon_path": str(find_saplogon_exe() or ""),
        "discovered_connections": discovered,
        "client_scripting": get_client_scripting_status(),
    }
    out.pop("password_dpapi", None)
    if include_decrypted_password:
        out["password"] = plain_pwd
    return out


def save_sap_config(updates: dict[str, Any]) -> dict[str, Any]:
    ensure_directories()
    existing: dict[str, Any] = {}
    if SAP_CONFIG_PATH.exists():
        try:
            existing = json.loads(SAP_CONFIG_PATH.read_text(encoding="utf-8"))
        except Exception:
            existing = {}

    for k in (
        "enabled",
        "auto_login",
        "connection_name",
        "client",
        "username",
        "language",
        "default_plant",
        "default_sloc",
        "date_format",
    ):
        if k in updates and updates[k] is not None:
            val = updates[k]
            existing[k] = val.strip() if isinstance(val, str) else val

    if "extra_allowed_tcodes" in updates and updates["extra_allowed_tcodes"] is not None:
        raw_tc = updates["extra_allowed_tcodes"]
        if isinstance(raw_tc, str):
            tc_list = [t.strip().upper() for t in re.split(r"[,;\s]+", raw_tc) if t.strip()]
        elif isinstance(raw_tc, list):
            tc_list = [str(t).strip().upper() for t in raw_tc if str(t).strip()]
        else:
            tc_list = ["ZMM07"]
        if "ZMM07" not in tc_list:
            tc_list.insert(0, "ZMM07")
        existing["extra_allowed_tcodes"] = sorted(set(tc_list))

    if "password" in updates and updates["password"] is not None:
        pwd_str = str(updates["password"])
        if pwd_str == "__CLEAR__":
            existing["password_dpapi"] = ""
        elif pwd_str.strip() != "":
            existing["password_dpapi"] = _encrypt_dpapi(pwd_str.strip())

    # Tự động bật quyền UserScripting phía máy trạm để không bị vướng popup hỏi quyền
    enable_client_scripting_silent()

    SAP_CONFIG_PATH.write_text(json.dumps(existing, ensure_ascii=False, indent=2), encoding="utf-8")
    return load_sap_config(include_decrypted_password=False)


def format_sap_date(date_str: str, fmt: str = "DD.MM.YYYY") -> str:
    """Chuẩn hóa chuỗi ngày (YYYY-MM-DD, DD/MM/YYYY, DD.MM.YYYY) sang định dạng ngày của user SAP."""
    s = date_str.strip()
    if not s:
        return ""
    parsed: dt.date | None = None
    for p_fmt in ("%Y-%m-%d", "%d.%m.%Y", "%d/%m/%Y", "%Y/%m/%d", "%d-%m-%Y", "%Y%m%d"):
        try:
            parsed = dt.datetime.strptime(s, p_fmt).date()
            break
        except ValueError:
            continue
    if not parsed:
        return s

    fmt_u = fmt.upper().strip()
    if fmt_u == "DD/MM/YYYY":
        return parsed.strftime("%d/%m/%Y")
    if fmt_u == "MM/DD/YYYY":
        return parsed.strftime("%m/%d/%Y")
    if fmt_u == "YYYY-MM-DD":
        return parsed.strftime("%Y-%m-%d")
    if fmt_u == "YYYY.MM.DD":
        return parsed.strftime("%Y.%m.%d")
    return parsed.strftime("%d.%m.%Y")


# ==================== BỘ ĐIỀU KHIỂN SAP GUI SCRIPTING ====================


class SapGuiConnector:
    """Bộ kết nối tự động vào SAP GUI for Windows (tự mở SAP Logon, tự đăng nhập, chạy T-Code chỉ đọc và trích xuất bảng ALV/List)."""

    def __init__(self) -> None:
        self._lock = threading.RLock()

    def get_allowed_tcodes(self) -> dict[str, str]:
        cfg = load_sap_config(include_decrypted_password=False)
        allowed = dict(DEFAULT_ALLOWED_TCODES)
        for tc in cfg.get("extra_allowed_tcodes", []):
            tc_u = tc.strip().upper().lstrip("/N").lstrip("/O")
            if tc_u and tc_u not in HARD_BLOCKED_TCODES and tc_u not in allowed:
                allowed[tc_u] = f"Báo cáo truy xuất tùy chỉnh ({tc_u})"
        return allowed

    def validate_tcode_readonly(self, tcode: str) -> str:
        clean = tcode.strip().upper()
        for prefix in ("/N", "/O"):
            if clean.startswith(prefix) and len(clean) > 2:
                clean = clean[2:]
        if not clean:
            raise ValueError("Mã lệnh T-Code không được để trống.")
        if clean in HARD_BLOCKED_TCODES:
            raise PermissionError(
                f"T-Code '{clean}' thuộc nhóm Tạo/Sửa/Hủy chứng từ hoặc Quản trị nên bị khóa an toàn (Chỉ cho phép T-Code tra cứu dữ liệu kho)."
            )
        allowed = self.get_allowed_tcodes()
        if clean not in allowed:
            # Cho phép các mã báo cáo Z... / Y... nếu người dùng hỏi trực tiếp nhưng cảnh báo nếu không nằm trong danh sách cấm
            if clean.startswith(("Z", "Y")):
                return clean
            raise PermissionError(
                f"T-Code '{clean}' chưa nằm trong danh sách T-Code truy xuất kho được cấp phép ({', '.join(list(allowed.keys())[:10])}...). Bạn có thể thêm mã này trong mục Cấu hình SAP nếu đây là lệnh xem báo cáo."
            )
        return clean

    def _try_acquire_scripting_engine(self):
        """Kết nối SAP GUI 64-bit thông qua COM Broker chính thức SapROTWr.SapROTWrapper (tránh lỗi 0x80070005 Access Denied trên Windows 11)."""
        try:
            rot_wrapper = win32com.client.Dispatch("SapROTWr.SapROTWrapper")
            sap_gui_auto = rot_wrapper.GetROTEntry("SAPGUI")
            if sap_gui_auto is not None:
                engine = sap_gui_auto.GetScriptingEngine
                if engine is not None:
                    return engine
        except Exception:
            pass

        try:
            sap_gui_auto = win32com.client.GetObject("SAPGUI")
            if sap_gui_auto is not None:
                return sap_gui_auto.GetScriptingEngine
        except Exception:
            pass
        return None

    def _get_sap_engine(self, launch_if_needed: bool = True):
        """Lấy đối tượng GuiApplication của SAP GUI; tự mở saplogon.exe nếu chưa chạy."""
        engine = self._try_acquire_scripting_engine()
        if engine is not None:
            return engine
        if not launch_if_needed:
            return None

        exe = find_saplogon_exe()
        if not exe:
            raise RuntimeError("Không tìm thấy phần mềm SAP Logon (saplogon.exe) trên máy tính này.")

        enable_client_scripting_silent()
        subprocess.Popen(
            [str(exe)],
            creationflags=subprocess.DETACHED_PROCESS | subprocess.CREATE_NEW_PROCESS_GROUP,
        )

        # Đợi SAP Logon khởi tạo COM Scripting Engine (tối đa 18 giây)
        for _ in range(36):
            time.sleep(0.5)
            engine = self._try_acquire_scripting_engine()
            if engine is not None:
                return engine
        raise RuntimeError(
            "Đã mở SAP Logon nhưng không kết nối được SAP GUI Scripting. Hãy kiểm tra SAP GUI Options -> Accessibility & Scripting -> Enable scripting."
        )

    def _find_existing_logged_in_session(self, engine, open_parallel_if_active: bool = True) -> Any | None:
        try:
            conn_count = engine.Children.Count
        except Exception:
            return None

        active_conn = None
        fallback_session = None
        for c_idx in range(conn_count):
            try:
                conn = engine.Children(c_idx)
                sess_count = conn.Children.Count
                for s_idx in range(sess_count):
                    sess = conn.Children(s_idx)
                    info = sess.Info
                    user = str(getattr(info, "User", "") or "").strip()
                    tx = str(getattr(info, "Transaction", "") or "").strip().upper()
                    busy = bool(getattr(sess, "Busy", False))
                    if user and tx != "S000" and not busy:
                        # Ưu tiên cửa sổ đang rảnh ở màn hình chính SAP Easy Access (SESSION_MANAGER) để không làm phiền cửa sổ người dùng đang gõ
                        if tx in {"SESSION_MANAGER", ""}:
                            return sess
                        if fallback_session is None:
                            fallback_session = sess
                            active_conn = conn
            except Exception:
                continue

        # Nếu tất cả cửa sổ đang mở đều đang chạy dở nghiệp vụ khác -> tự mở thêm 1 cửa sổ SAP song song mới (nếu chưa chạm giới hạn 5 cửa sổ)
        if fallback_session is not None and open_parallel_if_active and active_conn is not None:
            try:
                before_cnt = active_conn.Children.Count
                if before_cnt < 5:
                    fallback_session.CreateSession()
                    for _ in range(15):
                        time.sleep(0.2)
                        if active_conn.Children.Count > before_cnt:
                            return active_conn.Children(active_conn.Children.Count - 1)
            except Exception:
                pass

        return fallback_session

    def _ensure_session(self):
        """Đảm bảo có 1 phiên SAP đã đăng nhập sẵn sàng: dùng phiên đang mở hoặc tự mở SAP Logon & điền User/Pass."""
        cfg = load_sap_config(include_decrypted_password=True)
        engine = self._get_sap_engine(launch_if_needed=bool(cfg.get("auto_login", True)))
        if engine is None:
            raise RuntimeError("SAP Logon hiện chưa mở. Vui lòng mở SAP Logon hoặc bật chế độ 'Tự mở SAP Logon và tự đăng nhập' trong Cấu hình SAP.")

        existing = self._find_existing_logged_in_session(engine)
        if existing is not None:
            return existing

        # Kiểm tra xem đã có cửa sổ SAP đăng nhập thành công trên màn hình nhưng Server ẩn Scripting (thiếu quyền S_SCR) chưa
        open_sap_wins = list_open_sap_session_windows()
        logged_in_wins = [w for w in open_sap_wins if "SAP" in w[1].upper() and "SAP LOGON" not in w[1].upper()]
        if logged_in_wins and engine.Children.Count > 0 and all(engine.Children(i).Children.Count == 0 for i in range(engine.Children.Count)):
            win_title = logged_in_wins[0][1]
            raise PermissionError(
                f"Đã đăng nhập thành công vào SAP ('{win_title}'), nhưng máy chủ PRD 800 đang bật kiểm tra quyền Scripting theo từng tài khoản (sapgui/user_scripting_per_user = TRUE) và user '{cfg.get('username', 'VTMM-KHO')}' chưa được cấp quyền đối tượng S_SCR (ACTVT = 16). "
                "Vui lòng nhờ bộ phận IT SAP cấp thêm quyền S_SCR (ACTVT = 16) cho user VTMM-KHO để AI tự động bấm chạy ZMM07/MB51 sau bước đăng nhập; trong lúc chờ IT cấp quyền, bạn chỉ cần xuất file Excel từ ZMM07/MB51 lưu vào thư mục data/excel của KhoAI là AI tự động đọc ngay!"
            )

        # Nếu chưa có phiên nào đăng nhập -> Kiểm tra cấu hình tự đăng nhập
        if not cfg.get("auto_login", True):
            raise RuntimeError("Chưa có cửa sổ SAP nào đăng nhập sẵn. Vui lòng đăng nhập SAP hoặc bật tự động đăng nhập trong Cấu hình SAP.")

        conn_name = str(cfg.get("connection_name") or "").strip()
        username = str(cfg.get("username") or "").strip()
        password = str(cfg.get("password") or "").strip()
        client_no = str(cfg.get("client") or "").strip()
        lang = str(cfg.get("language") or "EN").strip() or "EN"

        if not conn_name:
            avail = [c["name"] for c in cfg.get("discovered_connections", [])]
            hint = f" Các hệ thống tìm thấy trên máy: {', '.join(avail)}" if avail else ""
            raise ValueError(
                f"Chưa cấu hình Tên hệ thống SAP (Connection Name) để tự mở.{hint} Vui lòng mở mục '🔷 Kết nối SAP' để điền Tên hệ thống, User và Password."
            )
        if not username or not password:
            raise ValueError(
                "Chưa lưu Tài khoản (User) hoặc Mật khẩu SAP trên máy. Vui lòng vào mục '🔷 Kết nối SAP' nhập User/Password một lần để AI tự động đăng nhập khi cần."
            )

        try:
            # Nếu đã có sẵn 1 cửa sổ màn hình đăng nhập S000 đang mở chờ, tái sử dụng luôn thay vì mở thêm cửa sổ mới
            conn = None
            for c_idx in range(engine.Children.Count):
                c_cand = engine.Children(c_idx)
                if c_cand.Children.Count > 0:
                    s_cand = c_cand.Children(0)
                    if str(getattr(s_cand.Info, "Transaction", "") or "").upper() == "S000":
                        conn = c_cand
                        break
            if conn is None:
                conn = engine.OpenConnection(conn_name, True)
        except Exception as exc:
            raise RuntimeError(
                f"Không mở được kết nối SAP '{conn_name}': {exc}. Hãy kiểm tra đúng tên hệ thống hiển thị trong SAP Logon hoặc kiểm tra VPN/mạng công ty."
            ) from exc

        if conn.Children.Count == 0:
            raise RuntimeError(
                "Máy chủ SAP chưa bật tham số 'sapgui/user_scripting = TRUE' hoặc kết nối mạng tới máy chủ SAP bị gián đoạn."
            )

        sess = conn.Children(0)
        time.sleep(0.4)

        # Kiểm tra xem có đang ở màn hình đăng nhập S000 không (tránh trường hợp SSO tự vào luôn)
        tx = str(getattr(sess.Info, "Transaction", "") or "").upper()
        if tx == "S000" or not str(getattr(sess.Info, "User", "") or "").strip():
            try:
                if client_no:
                    mandt_ctrl = sess.findById("wnd[0]/usr/txtRSYST-MANDT")
                    cur_mandt = str(getattr(mandt_ctrl, "Text", "") or "").strip()
                    if not cur_mandt or cur_mandt != client_no:
                        mandt_ctrl.Text = client_no
                sess.findById("wnd[0]/usr/txtRSYST-BNAME").Text = username
                sess.findById("wnd[0]/usr/pwdRSYST-BCODE").Text = password
                if lang:
                    sess.findById("wnd[0]/usr/txtRSYST-LANGU").Text = lang
                sess.findById("wnd[0]").sendVKey(0)
            except Exception as exc:
                raise RuntimeError(f"Lỗi khi điền thông tin đăng nhập SAP: {exc}") from exc

            # Đợi máy chủ SAP xác thực đăng nhập hoàn tất (tránh lỗi COM Access Denied khi session đang chuyển trạng thái)
            for _ in range(25):
                time.sleep(0.35)
                try:
                    sess = conn.Children(0)
                    if not bool(getattr(sess, "Busy", False)):
                        _ = sess.Children.Count
                        break
                except Exception:
                    continue

            # Xử lý các hộp thoại Popup sau đăng nhập (VD: License Information for Multiple Logons hoặc Thông báo hệ thống)
            for _ in range(5):
                try:
                    sess = conn.Children(0)
                    if sess.Children.Count <= 1:
                        break
                    wnd1 = sess.findById("wnd[1]")
                    # Kiểm tra xem có phải hộp thoại License Information for Multiple Logons không
                    has_multi_logon = False
                    try:
                        _ = sess.findById("wnd[1]/usr/radMULTI_LOGON_OPT3")
                        has_multi_logon = True
                    except Exception:
                        has_multi_logon = False

                    if has_multi_logon:
                        # LUÔN chọn OPT2 ("Continue without ending any other logons") bằng phương thức .select() chữ thường của SAP COM!
                        opt2 = sess.findById("wnd[1]/usr/radMULTI_LOGON_OPT2")
                        if not bool(getattr(opt2, "Changeable", True)):
                            raise RuntimeError(
                                "Tài khoản SAP đang được đăng nhập ở máy khác và máy chủ khóa chế độ đăng nhập song song (OPT2)."
                            )
                        opt2.select()
                        if not bool(getattr(opt2, "Selected", False)):
                            raise RuntimeError("Không thể tích chọn OPT2 trên hộp thoại Multiple Logons của SAP.")

                    try:
                        sess.findById("wnd[1]/tbar[0]/btn[0]").press()
                    except Exception:
                        wnd1.sendVKey(0)
                    for _ in range(15):
                        time.sleep(0.25)
                        try:
                            if conn.Children.Count == 0:
                                break
                            sess = conn.Children(0)
                            if not bool(getattr(sess, "Busy", False)):
                                break
                        except Exception:
                            continue
                except RuntimeError:
                    raise
                except Exception:
                    break

            # Nếu sau khi xác nhận đăng nhập thành công mà conn.Children.Count chuyển về 0 -> User đã vào SAP nhưng thiếu quyền S_SCR trên Server
            if conn.Children.Count == 0:
                time.sleep(0.8)
                post_wins = list_open_sap_session_windows()
                if post_wins:
                    raise PermissionError(
                        f"Đã tự mở SAP Logon và tự động đăng nhập thành công tài khoản '{username}' vào '{conn_name}' ('{post_wins[0][1]}')! "
                        f"Tuy nhiên, máy chủ SAP '{conn_name}' đang giới hạn quyền Scripting sau đăng nhập nên user '{username}' cần được IT SAP cấp thêm đối tượng phân quyền S_SCR (ACTVT = 16) để AI tự động điều khiển ZMM07 / MB51. "
                        "Trong thời gian chờ IT cấp S_SCR, bất kỳ file Excel (.xlsx) nào bạn xuất từ ZMM07 / MB51 vào thư mục 'data/excel' đều sẽ được KhoAI tự động phát hiện và nạp tức thì!"
                    )
                raise RuntimeError("Phiên đăng nhập SAP đã bị đóng từ phía máy chủ.")

            sess = conn.Children(0)

            # Kiểm tra thanh trạng thái xem có lỗi sai mật khẩu / khóa tài khoản không (KHÔNG tự thử lại để tránh khóa User!)
            try:
                sbar = sess.findById("wnd[0]/sbar")
                msg_type = str(getattr(sbar, "MessageType", "") or "").upper()
                msg_text = str(getattr(sbar, "Text", "") or "").strip()
                if msg_type in {"E", "A"} and (
                    str(getattr(sess.Info, "Transaction", "") or "").upper() == "S000"
                    or not str(getattr(sess.Info, "User", "") or "").strip()
                ):
                    raise RuntimeError(
                        f"Đăng nhập SAP thất bại: '{msg_text}'. Hệ thống dừng ngay không thử lại để bảo vệ tài khoản SAP khỏi bị khóa. Vui lòng kiểm tra lại User/Password trong Cấu hình SAP."
                    )
            except RuntimeError:
                raise
            except Exception:
                pass

        return sess

    def test_connection(self) -> dict[str, Any]:
        """Kiểm tra kết nối trực tiếp tới SAP GUI (hoặc tự đăng nhập nếu đã cấu hình)."""
        with self._lock:
            pythoncom.CoInitialize()
            try:
                sess = self._ensure_session()
                info = sess.Info
                return {
                    "connected": True,
                    "system_name": str(getattr(info, "SystemName", "") or ""),
                    "client": str(getattr(info, "Client", "") or ""),
                    "user": str(getattr(info, "User", "") or ""),
                    "transaction": str(getattr(info, "Transaction", "") or ""),
                    "program": str(getattr(info, "Program", "") or ""),
                    "application_server": str(getattr(info, "ApplicationServer", "") or ""),
                }
            finally:
                pythoncom.CoUninitialize()

    # ==================== QUÉT MÀN HÌNH NHẬP LIỆU T-CODE (HỖ TRỢ ZMM07 & MỌI T-CODE) ====================

    def _collect_usr_controls(self, container, out_fields: list[dict[str, Any]], labels_by_top: dict[int, list[tuple[int, str]]]) -> None:
        try:
            count = container.Children.Count
        except Exception:
            return

        for i in range(count):
            try:
                child = container.Children(i)
                ctype = str(getattr(child, "Type", "") or "")
                cid = str(getattr(child, "Id", "") or "")
                cname = str(getattr(child, "Name", "") or "")

                if ctype == "GuiLabel":
                    top = int(getattr(child, "Top", 0) or 0)
                    left = int(getattr(child, "Left", 0) or 0)
                    txt = str(getattr(child, "Text", "") or "").strip()
                    if txt:
                        labels_by_top.setdefault(top, []).append((left, txt))

                elif ctype in {"GuiCTextField", "GuiTextField", "GuiCheckBox", "GuiRadioButton", "GuiComboBox", "GuiButton"}:
                    if ctype == "GuiButton":
                        # Ghi nhận các nút Multiple Selection (%_..._VALU_PUSH) để điền danh sách nhiều Plant / nhiều Kho SLoc
                        if "VALU_PUSH" in cname.upper() or "VALU_PUSH" in cid.upper():
                            out_fields.append({
                                "id": cid,
                                "name": cname,
                                "type": ctype,
                                "top": int(getattr(child, "Top", 0) or 0),
                                "left": int(getattr(child, "Left", 0) or 0),
                                "tooltip": str(getattr(child, "Tooltip", "") or ""),
                                "current_value": "",
                                "max_length": 0,
                            })
                        continue
                    changeable = bool(getattr(child, "Changeable", True))
                    if changeable:
                        top = int(getattr(child, "Top", 0) or 0)
                        left = int(getattr(child, "Left", 0) or 0)
                        tooltip = str(getattr(child, "AccTooltip", "") or getattr(child, "DefaultTooltip", "") or "").strip()
                        val = ""
                        if ctype in {"GuiCheckBox", "GuiRadioButton"}:
                            val = str(bool(getattr(child, "Selected", False)))
                        else:
                            val = str(getattr(child, "Text", "") or "")
                        out_fields.append({
                            "id": cid,
                            "name": cname,
                            "type": ctype,
                            "top": top,
                            "left": left,
                            "tooltip": tooltip,
                            "current_value": val,
                            "max_length": int(getattr(child, "MaxLength", 0) or 0),
                        })

                # Duyệt đệ quy vào các khung Subscreen / TabStrip / ScrollContainer
                if ctype in {"GuiSimpleContainer", "GuiScrollContainer", "GuiUserArea", "GuiTabStrip", "GuiTab", "GuiBox"}:
                    self._collect_usr_controls(child, out_fields, labels_by_top)
            except Exception:
                continue

    def _attach_human_labels(self, fields: list[dict[str, Any]], labels_by_top: dict[int, list[tuple[int, str]]]) -> list[dict[str, Any]]:
        for f in fields:
            best_label = ""
            ftop = f["top"]
            fleft = f["left"]
            # Tìm nhãn GuiLabel nằm cùng dòng (chênh lệch Top <= 4px) và nằm bên trái ô nhập
            candidate_labels: list[tuple[int, str]] = []
            for l_top, items in labels_by_top.items():
                if abs(l_top - ftop) <= 5:
                    for l_left, l_txt in items:
                        if l_left <= fleft:
                            candidate_labels.append((fleft - l_left, l_txt))
            if candidate_labels:
                candidate_labels.sort(key=lambda x: x[0])
                best_label = candidate_labels[0][1]
            f["label"] = best_label or f["tooltip"] or f["name"]
        return fields

    def inspect_tcode_screen(self, tcode: str) -> dict[str, Any]:
        """Mở màn hình T-Code (VD: ZMM07, MB51) và trả về danh sách toàn bộ các ô tham số lọc trên màn hình đó."""
        clean_tc = self.validate_tcode_readonly(tcode)
        with self._lock:
            pythoncom.CoInitialize()
            try:
                sess = self._ensure_session()
                sess.StartTransaction(clean_tc)
                time.sleep(0.4)

                usr = sess.findById("wnd[0]/usr")
                fields: list[dict[str, Any]] = []
                labels_by_top: dict[int, list[tuple[int, str]]] = {}
                self._collect_usr_controls(usr, fields, labels_by_top)
                fields = self._attach_human_labels(fields, labels_by_top)

                title = str(getattr(sess.findById("wnd[0]"), "Text", "") or clean_tc)
                return {
                    "tcode": clean_tc,
                    "screen_title": title,
                    "fields_count": len([f for f in fields if f["type"] != "GuiButton"]),
                    "fields": [
                        {
                            "name": f["name"],
                            "label": f["label"],
                            "type": f["type"],
                            "current_value": f["current_value"],
                            "id": f["id"],
                        }
                        for f in fields
                        if f["type"] != "GuiButton"
                    ],
                }
            finally:
                pythoncom.CoUninitialize()

    # ==================== ĐIỀN THAM SỐ THÔNG MINH & CHẠY BÁO CÁO SAP ====================

    def _parse_multi_values(self, raw_val: str) -> list[str]:
        if not raw_val:
            return []
        parts = [p.strip() for p in re.split(r"[,;\s]+", raw_val.strip()) if p.strip()]
        seen: set[str] = set()
        out: list[str] = []
        for p in parts:
            if p not in seen:
                seen.add(p)
                out.append(p)
        return out

    def _fill_sap_multiple_selection_popup(
        self,
        sess,
        low_field: dict[str, Any],
        all_controls: list[dict[str, Any]],
        values: list[str],
    ) -> bool:
        """Nhấn nút Multiple Selection (⇨) cạnh trường SELECT-OPTIONS và điền toàn bộ danh sách mã (VD: 8 Plant hoặc 9 Kho SLoc)."""
        base_name = low_field["name"].upper()
        if base_name.endswith("-LOW"):
            base_name = base_name[:-4]

        # Tìm nút VALU_PUSH tương ứng với tên trường (VD: %_WERKS_%_APP_%-VALU_PUSH hoặc %_S_LGORT_%_APP_%-VALU_PUSH)
        push_btn_id = ""
        for ctrl in all_controls:
            if ctrl["type"] == "GuiButton":
                cu = ctrl["name"].upper()
                if f"%_{base_name}_%" in cu and "VALU_PUSH" in cu:
                    push_btn_id = ctrl["id"]
                    break
        if not push_btn_id:
            # Thử đoán ID chuẩn trên cùng container cha của low_field
            parent_prefix = low_field["id"].rsplit("/", 1)[0]
            candidate_id = f"{parent_prefix}/btn%_{base_name}_%_APP_%-VALU_PUSH"
            try:
                _ = sess.findById(candidate_id)
                push_btn_id = candidate_id
            except Exception:
                return False

        try:
            sess.findById(push_btn_id).press()
            time.sleep(0.25)
            wnd1 = sess.findById("wnd[1]")

            # Xóa các giá trị cũ trong popup Multiple Selection nếu có (btn[16] = Delete Entire Selection)
            try:
                sess.findById("wnd[1]/tbar[0]/btn[16]").press()
                time.sleep(0.15)
            except Exception:
                pass

            tbl_id = "wnd[1]/usr/tabsTAB_STRIP/tabpSIVA/ssubSCREEN_HEADER:SAPLALDB:3010/tblSAPLALDBSINGLE"
            tbl = sess.findById(tbl_id)
            vis_rows = max(1, int(getattr(tbl, "VisibleRowCount", 7) or 7))

            # Điền từng trang trong bảng Single Values (mỗi lần cuộn không làm đụng tới Clipboard của người dùng)
            idx = 0
            total = len(values)
            while idx < total:
                tbl = sess.findById(tbl_id)
                chunk = values[idx : idx + vis_rows]
                for offset, code in enumerate(chunk):
                    cell_id = f"{tbl_id}/ctxtRSCSEL_255-SLOW_I[1,{offset}]"
                    try:
                        cell = sess.findById(cell_id)
                    except Exception:
                        cell = sess.findById(f"{tbl_id}/txtRSCSEL_255-SLOW_I[1,{offset}]")
                    cell.Text = code
                idx += len(chunk)
                if idx < total:
                    wnd1.sendVKey(0)
                    time.sleep(0.12)
                    tbl = sess.findById(tbl_id)
                    tbl.VerticalScrollbar.Position = idx
                    time.sleep(0.12)

            # Nhấn F8 (Copy / Execute trong popup Multiple Selection)
            try:
                sess.findById("wnd[1]/tbar[0]/btn[8]").press()
            except Exception:
                wnd1.sendVKey(8)
            time.sleep(0.2)
            return True
        except Exception:
            # Đóng popup wnd[1] an toàn nếu gặp lỗi bất ngờ
            try:
                if sess.Children.Count > 1:
                    sess.findById("wnd[1]").sendVKey(12)
            except Exception:
                pass
            return False

    def _smart_fill_selection_screen(
        self,
        sess,
        fields: list[dict[str, Any]],
        params: dict[str, Any],
        cfg: dict[str, Any],
    ) -> list[str]:
        """Tự động ánh xạ các tham số kho chuẩn (hỗ trợ cả danh sách nhiều Plant & nhiều Kho SLoc) vào T-Code chuẩn & ZMM07."""
        applied_log: list[str] = []
        date_fmt = cfg.get("date_format", "DD.MM.YYYY")

        plant_raw = str(params.get("plant") or cfg.get("default_plant") or "").strip()
        sloc_raw = str(params.get("storage_location") or cfg.get("default_sloc") or "").strip()
        material = str(params.get("material") or "").strip()
        material_to = str(params.get("material_to") or "").strip()
        batch = str(params.get("batch") or "").strip()
        move_type = str(params.get("movement_type") or "").strip()
        mat_doc = str(params.get("material_doc") or "").strip()
        po_num = str(params.get("po_number") or "").strip()
        vendor = str(params.get("vendor") or "").strip()
        date_from = format_sap_date(str(params.get("date_from") or ""), date_fmt)
        date_to = format_sap_date(str(params.get("date_to") or ""), date_fmt)

        # Quy tắc khớp hậu tố/gốc tên trường ABAP phổ biến (hỗ trợ cả MATNR-LOW, S_MATNR-LOW, SO_MATNR-LOW, P_MATNR, RM07M-MATNR...)
        def find_field(patterns: list[str], high: bool = False) -> dict[str, Any] | None:
            suffix = "-HIGH" if high else "-LOW"
            for pat in patterns:
                for f in fields:
                    if f["type"] not in {"GuiCTextField", "GuiTextField"}:
                        continue
                    fu = f["name"].upper()
                    if high:
                        if pat in fu and fu.endswith("-HIGH"):
                            return f
                    else:
                        if (pat in fu and fu.endswith(suffix)) or fu in {pat, f"P_{pat}", f"PA_{pat}", f"S_{pat}", f"SO_{pat}"}:
                            return f
                        if pat in fu and not fu.endswith("-HIGH"):
                            return f
            return None

        def set_single_or_multi(f_meta: dict[str, Any] | None, raw_value: str, desc: str) -> None:
            if not f_meta or not raw_value:
                return
            vals = self._parse_multi_values(raw_value)
            if not vals:
                return
            if len(vals) == 1:
                try:
                    sess.findById(f_meta["id"]).Text = vals[0]
                    applied_log.append(f"{desc} ({f_meta['name']}) = '{vals[0]}'")
                except Exception:
                    pass
                return

            # Nếu có nhiều mã (VD: 8 Plant hoặc 9 Kho SLoc), tự điền qua nút Multiple Selection (⇨)
            if self._fill_sap_multiple_selection_popup(sess, f_meta, fields, vals):
                applied_log.append(f"{desc} ({f_meta['name']} - Multiple Selection {len(vals)} mã) = {vals}")
            else:
                # Dự phòng cho màn hình chỉ nhận 1 ô đơn (VD: MMBE hoặc P_WERKS đơn): điền mã đầu tiên
                try:
                    sess.findById(f_meta["id"]).Text = vals[0]
                    applied_log.append(f"{desc} ({f_meta['name']} - ô đơn) = '{vals[0]}'")
                except Exception:
                    pass

        set_single_or_multi(find_field(["MATNR", "EMATN"]), material, "Material")
        if material_to:
            set_single_or_multi(find_field(["MATNR", "EMATN"], high=True), material_to, "Material To")
        set_single_or_multi(find_field(["WERKS", "PLANT"]), plant_raw, "Plant")
        set_single_or_multi(find_field(["LGORT", "SLOC", "STOR"]), sloc_raw, "Storage Loc")
        set_single_or_multi(find_field(["CHARG", "BATCH"]), batch, "Batch/Lot")
        set_single_or_multi(find_field(["BWART", "MOV"]), move_type, "Movement Type")
        set_single_or_multi(find_field(["MBLNR", "MATDOC"]), mat_doc, "Material Doc")
        set_single_or_multi(find_field(["EBELN"]), po_num, "PO Number")
        set_single_or_multi(find_field(["LIFNR", "VENDOR"]), vendor, "Vendor")
        if date_from:
            f_df = find_field(["BUDAT", "BLDAT", "DATUM", "ERDAT", "BDTER", "EINDT"])
            if f_df:
                try:
                    sess.findById(f_df["id"]).Text = date_from
                    applied_log.append(f"Date From ({f_df['name']}) = '{date_from}'")
                except Exception:
                    pass
        if date_to:
            f_dt = find_field(["BUDAT", "BLDAT", "DATUM", "ERDAT", "BDTER", "EINDT"], high=True)
            if f_dt:
                try:
                    sess.findById(f_dt["id"]).Text = date_to
                    applied_log.append(f"Date To ({f_dt['name']}) = '{date_to}'")
                except Exception:
                    pass

        # Đối với MB51 / MB52: tự chọn chế độ ALV Flat List để xuất cột chuẩn nhất nếu có trên màn hình
        for f in fields:
            fu = f["name"].upper()
            if fu in {"RFLAT_L", "PA_FLT"} and f["type"] == "GuiRadioButton":
                try:
                    sess.findById(f["id"]).select()
                except Exception:
                    pass
            elif fu in {"RFLAT_L", "PA_FLT"} and f["type"] == "GuiCheckBox":
                try:
                    sess.findById(f["id"]).selected = True
                except Exception:
                    pass

        # Áp dụng các trường tùy chỉnh cụ thể (custom_fields) do AI chỉ định sau khi inspect ZMM07
        custom_fields = params.get("custom_fields") or {}
        if isinstance(custom_fields, dict):
            by_name_or_id = {}
            for f in fields:
                by_name_or_id[f["name"].upper()] = f
                by_name_or_id[f["id"]] = f
            for k, v in custom_fields.items():
                target = by_name_or_id.get(str(k).strip().upper()) or by_name_or_id.get(str(k).strip())
                if not target:
                    # Khớp gần đúng theo label tiếng Anh / tiếng Việt
                    k_norm = strip_accents(str(k))
                    for f in fields:
                        if k_norm and k_norm in strip_accents(f["label"] + " " + f["name"]):
                            target = f
                            break
                if target:
                    try:
                        ctrl = sess.findById(target["id"])
                        if target["type"] == "GuiRadioButton":
                            if str(v).lower() in {"true", "1", "x", "yes"}:
                                ctrl.select()
                        elif target["type"] == "GuiCheckBox":
                            ctrl.selected = str(v).lower() in {"true", "1", "x", "yes"}
                        else:
                            ctrl.Text = str(v)
                        applied_log.append(f"Custom ({target['name']}) = '{v}'")
                    except Exception:
                        pass

        return applied_log

    # ==================== TRÍCH XUẤT BẢNG DỮ LIỆU KẾT QUẢ (ALV GRID / TREE / TABLE / ABAP LIST) ====================

    def _find_controls_by_type(self, container, target_types: set[str], found: list[Any]) -> None:
        try:
            cnt = container.Children.Count
        except Exception:
            return
        for i in range(cnt):
            try:
                ch = container.Children(i)
                ctype = str(getattr(ch, "Type", "") or "")
                subtype = str(getattr(ch, "SubType", "") or "")
                if ctype in target_types or subtype in target_types:
                    found.append(ch)
                if ctype in {"GuiUserArea", "GuiCustomControl", "GuiSplitterContainer", "GuiShell", "GuiDockShell", "GuiContainerShell", "GuiSimpleContainer", "GuiScrollContainer", "GuiTabStrip", "GuiTab"}:
                    self._find_controls_by_type(ch, target_types, found)
            except Exception:
                continue

    def _extract_alv_grid(self, grid, max_rows: int = 250) -> tuple[list[str], list[dict[str, Any]], int]:
        total_rows = int(getattr(grid, "RowCount", 0) or 0)
        if total_rows <= 0:
            return [], [], 0

        col_order = grid.ColumnOrder
        col_keys: list[str] = []
        col_headers: list[str] = []
        used_headers: set[str] = set()

        for c_idx in range(col_order.Count):
            ckey = str(col_order(c_idx))
            title = ""
            try:
                titles = grid.GetColumnTitles(ckey)
                if titles and titles.Count > 0:
                    title = str(titles(0) or "").strip()
            except Exception:
                pass
            if not title:
                try:
                    title = str(grid.GetDisplayedColumnTitle(ckey) or "").strip()
                except Exception:
                    title = ckey
            clean_title = title or ckey
            if clean_title in used_headers:
                clean_title = f"{clean_title}_{ckey}"
            used_headers.add(clean_title)
            col_keys.append(ckey)
            col_headers.append(clean_title)

        limit = min(total_rows, max(1, max_rows))
        vis_count = max(15, int(getattr(grid, "VisibleRowCount", 30) or 30))
        rows_out: list[dict[str, Any]] = []

        for r_idx in range(limit):
            # Cuộn ALV Grid định kỳ để SAP nạp dữ liệu các dòng bên dưới (lazy loading)
            if r_idx > 0 and r_idx % vis_count == 0:
                try:
                    grid.FirstVisibleRow = r_idx
                except Exception:
                    pass
            row_dict: dict[str, Any] = {}
            has_val = False
            for ckey, header in zip(col_keys, col_headers):
                try:
                    val = str(grid.GetCellValue(r_idx, ckey) or "").strip()
                except Exception:
                    val = ""
                if val:
                    has_val = True
                row_dict[header] = val
            if has_val:
                rows_out.append(row_dict)

        return col_headers, rows_out, total_rows

    def _extract_gui_tree(self, tree, max_nodes: int = 200) -> tuple[list[str], list[dict[str, Any]], int]:
        """Trích xuất cây tồn kho phân cấp (điển hình là T-Code MMBE)."""
        try:
            keys = tree.GetAllNodeKeys()
        except Exception:
            return [], [], 0
        if not keys or keys.Count == 0:
            return [], [], 0

        col_names: list[str] = []
        try:
            c_names = tree.GetColumnNames()
            if c_names:
                for i in range(c_names.Count):
                    col_names.append(str(c_names(i)))
        except Exception:
            pass

        col_titles: list[str] = ["Cấp độ / Kho / Lô"]
        for cn in col_names[1:]:
            try:
                t = str(tree.GetColumnTitleFromName(cn) or cn).strip()
            except Exception:
                t = cn
            col_titles.append(t or cn)

        total = keys.Count
        limit = min(total, max_nodes)
        rows: list[dict[str, Any]] = []
        for idx in range(limit):
            nkey = keys(idx)
            row: dict[str, Any] = {}
            try:
                node_txt = str(tree.GetNodeTextByKey(nkey) or "").strip()
            except Exception:
                node_txt = str(nkey)
            row["Cấp độ / Kho / Lô"] = node_txt
            for cn, ct in zip(col_names[1:], col_titles[1:]):
                try:
                    val = str(tree.GetItemText(nkey, cn) or "").strip()
                except Exception:
                    val = ""
                row[ct] = val
            rows.append(row)

        return col_titles, rows, total

    def _extract_table_control(self, tbl, max_rows: int = 150) -> tuple[list[str], list[dict[str, Any]], int]:
        cols = tbl.Columns
        headers: list[str] = []
        for c_idx in range(cols.Count):
            try:
                h = str(cols(c_idx).Title or f"Col_{c_idx + 1}").strip()
            except Exception:
                h = f"Col_{c_idx + 1}"
            headers.append(h)

        total = int(getattr(tbl, "RowCount", 0) or 0)
        vis = int(getattr(tbl, "VisibleRowCount", 20) or 20)
        limit = min(max(total, vis), max_rows)
        rows_out: list[dict[str, Any]] = []

        for r in range(min(vis, limit)):
            row_dict: dict[str, Any] = {}
            non_empty = False
            for c_idx, h in enumerate(headers):
                try:
                    cell = tbl.GetCell(r, c_idx)
                    val = str(getattr(cell, "Text", "") or "").strip()
                except Exception:
                    val = ""
                if val:
                    non_empty = True
                row_dict[h] = val
            if non_empty:
                rows_out.append(row_dict)

        return headers, rows_out, len(rows_out)

    def _extract_abap_list_labels(self, usr, max_lines: int = 200) -> tuple[list[str], list[dict[str, Any]], int]:
        """Trích xuất báo cáo dạng ABAP List cổ điển (các GuiLabel xếp theo dòng Top, cột Left)."""
        by_row: dict[int, list[tuple[int, str]]] = {}
        try:
            cnt = usr.Children.Count
        except Exception:
            return [], [], 0

        for i in range(cnt):
            try:
                ch = usr.Children(i)
                if str(getattr(ch, "Type", "")) == "GuiLabel":
                    txt = str(getattr(ch, "Text", "") or "").strip()
                    if txt and not set(txt).issubset({"-", "_", "|"}):
                        top = int(getattr(ch, "Top", 0) or 0)
                        left = int(getattr(ch, "Left", 0) or 0)
                        by_row.setdefault(top, []).append((left, txt))
            except Exception:
                continue

        if not by_row:
            return [], [], 0

        sorted_tops = sorted(by_row.keys())[:max_lines]
        lines_out: list[dict[str, Any]] = []
        for idx, top in enumerate(sorted_tops, start=1):
            parts = [txt for _, txt in sorted(by_row[top], key=lambda x: x[0])]
            lines_out.append({"Dong": idx, "Noi_Dung": " | ".join(parts)})
        return ["Dong", "Noi_Dung"], lines_out, len(by_row)

    def run_report(self, tcode: str, params: dict[str, Any] | None = None, max_rows: int = 250) -> dict[str, Any]:
        """Thực thi T-Code tra cứu trên SAP GUI, trích xuất bảng dữ liệu kết quả và trả về JSON có cấu trúc."""
        params = params or {}
        clean_tc = self.validate_tcode_readonly(tcode)
        cfg = load_sap_config(include_decrypted_password=False)

        with self._lock:
            pythoncom.CoInitialize()
            try:
                sess = self._ensure_session()
                sess.StartTransaction(clean_tc)
                time.sleep(0.4)

                usr = sess.findById("wnd[0]/usr")
                fields: list[dict[str, Any]] = []
                labels_by_top: dict[int, list[tuple[int, str]]] = {}
                self._collect_usr_controls(usr, fields, labels_by_top)
                fields = self._attach_human_labels(fields, labels_by_top)

                # Nạp Variant nếu người dùng chỉ định
                variant = str(params.get("variant") or "").strip()
                if variant:
                    for f in fields:
                        if "ALV" in f["name"].upper() or "VARI" in f["name"].upper():
                            try:
                                sess.findById(f["id"]).Text = variant
                                break
                            except Exception:
                                pass

                applied_filters = self._smart_fill_selection_screen(sess, fields, params, cfg)

                # Nhấn F8 (Execute); với các T-Code xem đơn lẻ (MM03, MB03, ME23N, VL03N) nhấn Enter nếu cần
                wnd0 = sess.findById("wnd[0]")
                if clean_tc in {"MB03", "MM03", "MB23", "VL03N"}:
                    wnd0.sendVKey(0)
                else:
                    wnd0.sendVKey(8)

                # Đợi SAP xử lý xong truy vấn
                for _ in range(60):
                    if not bool(getattr(sess, "Busy", False)):
                        break
                    time.sleep(0.25)
                time.sleep(0.3)

                # Đóng popup thông báo thông tin nhẹ nếu có (VD: vượt ngưỡng cảnh báo dòng)
                popup_msg = ""
                if sess.Children.Count > 1:
                    try:
                        wnd1 = sess.findById("wnd[1]")
                        popup_msg = str(getattr(wnd1, "Text", "") or "")
                        wnd1.sendVKey(0)
                        time.sleep(0.3)
                    except Exception:
                        pass

                sbar = sess.findById("wnd[0]/sbar")
                status_type = str(getattr(sbar, "MessageType", "") or "")
                status_msg = str(getattr(sbar, "Text", "") or "").strip()
                screen_title = str(getattr(sess.findById("wnd[0]"), "Text", "") or clean_tc)

                # Tìm bảng kết quả theo thứ tự ưu tiên: ALV Grid -> Tree (MMBE) -> TableControl -> ABAP List / Screen Fields
                usr_after = sess.findById("wnd[0]/usr")

                grids: list[Any] = []
                self._find_controls_by_type(usr_after, {"GuiGridView", "GridView"}, grids)
                if grids:
                    cols, rows, total_cnt = self._extract_alv_grid(grids[0], max_rows=max_rows)
                    return {
                        "tcode": clean_tc,
                        "screen_title": screen_title,
                        "view_type": "ALV_GRID",
                        "applied_filters": applied_filters,
                        "sap_status_message": status_msg,
                        "sap_status_type": status_type,
                        "total_rows_in_sap": total_cnt,
                        "returned_rows": len(rows),
                        "columns": cols,
                        "rows": rows,
                    }

                trees: list[Any] = []
                self._find_controls_by_type(usr_after, {"GuiTree", "Tree"}, trees)
                if trees:
                    cols, rows, total_cnt = self._extract_gui_tree(trees[0], max_nodes=max_rows)
                    return {
                        "tcode": clean_tc,
                        "screen_title": screen_title,
                        "view_type": "SAP_TREE",
                        "applied_filters": applied_filters,
                        "sap_status_message": status_msg,
                        "sap_status_type": status_type,
                        "total_rows_in_sap": total_cnt,
                        "returned_rows": len(rows),
                        "columns": cols,
                        "rows": rows,
                    }

                tables: list[Any] = []
                self._find_controls_by_type(usr_after, {"GuiTableControl"}, tables)
                if tables:
                    cols, rows, total_cnt = self._extract_table_control(tables[0], max_rows=max_rows)
                    return {
                        "tcode": clean_tc,
                        "screen_title": screen_title,
                        "view_type": "TABLE_CONTROL",
                        "applied_filters": applied_filters,
                        "sap_status_message": status_msg,
                        "sap_status_type": status_type,
                        "total_rows_in_sap": total_cnt,
                        "returned_rows": len(rows),
                        "columns": cols,
                        "rows": rows,
                    }

                cols, rows, total_cnt = self._extract_abap_list_labels(usr_after, max_lines=max_rows)
                if rows:
                    return {
                        "tcode": clean_tc,
                        "screen_title": screen_title,
                        "view_type": "ABAP_LIST",
                        "applied_filters": applied_filters,
                        "sap_status_message": status_msg,
                        "sap_status_type": status_type,
                        "total_rows_in_sap": total_cnt,
                        "returned_rows": len(rows),
                        "columns": cols,
                        "rows": rows,
                    }

                # Nếu vẫn ở màn hình nhập liệu (VD: không có dữ liệu khớp hoặc thiếu trường bắt buộc trên ZMM07)
                out_fields: list[dict[str, Any]] = []
                out_labels: dict[int, list[tuple[int, str]]] = {}
                self._collect_usr_controls(usr_after, out_fields, out_labels)
                out_fields = self._attach_human_labels(out_fields, out_labels)
                return {
                    "tcode": clean_tc,
                    "screen_title": screen_title,
                    "view_type": "SCREEN_FIELDS",
                    "applied_filters": applied_filters,
                    "sap_status_message": status_msg or popup_msg or "Không có bảng danh sách trả về (hãy kiểm tra thông báo thanh trạng thái SAP hoặc tham số bắt buộc).",
                    "sap_status_type": status_type,
                    "total_rows_in_sap": 0,
                    "returned_rows": 0,
                    "screen_fields": [
                        {"name": f["name"], "label": f["label"], "value": f["current_value"]}
                        for f in out_fields[:40]
                    ],
                }
            finally:
                pythoncom.CoUninitialize()
