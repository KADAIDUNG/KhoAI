from __future__ import annotations

import os
import sys
from pathlib import Path
from dotenv import load_dotenv, set_key

APP_VERSION = "2.1.7"

if getattr(sys, "frozen", False):
    BASE_DIR = Path(sys.executable).resolve().parent
else:
    BASE_DIR = Path(__file__).resolve().parent.parent
DATA_DIR = BASE_DIR / "data"
EXCEL_DIR = DATA_DIR / "excel"
GSHEETS_DIR = DATA_DIR / "gsheets"
SOP_DIR = DATA_DIR / "sop"
DB_PATH = DATA_DIR / "warehouse_cache.db"
GOOGLE_SHEETS_CONFIG_PATH = DATA_DIR / "google_sheets.json"
ENV_PATH = BASE_DIR / ".env"

DEFAULT_GEMINI_API_KEY = ""

SUPPORTED_MODELS = [
    {
        "id": "gemini-4-hydrogen",
        "label": "Gemini 4 Hydrogen (Khuyên dùng - Nhanh & Cân bằng)",
        "description": "Tối ưu cho tác vụ agentic, gọi hàm truy vấn kho và trả lời tức thì.",
    },
    {
        "id": "gemini-4-argon",
        "label": "Gemini 4 Argon (Phân tích chuyên sâu)",
        "description": "Phù hợp phân tích báo cáo phức tạp, đối chiếu nhiều bảng số liệu.",
    },
    {
        "id": "gemini-4-carbon",
        "label": "Gemini 4 Carbon (Suy luận cao cấp nhất)",
        "description": "Mô hình mạnh nhất cho các bài toán kiểm toán kho và suy luận đa bước.",
    },
    {
        "id": "gemini-3.5-flash-lite",
        "label": "Gemini 3.5 Flash-Lite (Siêu tốc & Tiết kiệm)",
        "description": "Tốc độ phản hồi cực nhanh cho tra cứu ngắn trên điện thoại.",
    },
    {
        "id": "gemini-3.1-flash-lite",
        "label": "Gemini 3.1 Flash-Lite (Ổn định cao & Phản hồi tức thì)",
        "description": "Rất ổn định khi máy chủ giờ cao điểm quá tải.",
    },
]

VALID_MODEL_IDS = {m["id"] for m in SUPPORTED_MODELS}


def ensure_directories() -> None:
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    EXCEL_DIR.mkdir(parents=True, exist_ok=True)
    GSHEETS_DIR.mkdir(parents=True, exist_ok=True)
    SOP_DIR.mkdir(parents=True, exist_ok=True)


def reload_env() -> None:
    if ENV_PATH.exists():
        load_dotenv(ENV_PATH, override=True)
    else:
        load_dotenv(override=False)


def get_settings() -> dict:
    reload_env()
    api_key = os.getenv("GEMINI_API_KEY", "").strip() or DEFAULT_GEMINI_API_KEY
    default_model = "gemini-3.5-flash-lite" if sys.platform != "win32" else "gemini-4-hydrogen"
    model = os.getenv("GEMINI_MODEL", "").strip() or default_model
    if model not in VALID_MODEL_IDS:
        model = default_model
    google_sheet_url = os.getenv("GOOGLE_SHEET_URL", "").strip()
    try:
        auto_sync_minutes = int(os.getenv("AUTO_SYNC_MINUTES", "15" if sys.platform != "win32" else "5"))
    except ValueError:
        auto_sync_minutes = 15 if sys.platform != "win32" else 5
    if sys.platform != "win32" and 0 < auto_sync_minutes < 15:
        auto_sync_minutes = 15

    masked_key = ""
    if api_key:
        if len(api_key) > 8:
            masked_key = f"{api_key[:4]}...{api_key[-4:]}"
        else:
            masked_key = "****"

    return {
        "api_key": api_key,
        "has_api_key": bool(api_key),
        "masked_api_key": masked_key,
        "model": model,
        "google_sheet_url": google_sheet_url,
        "auto_sync_minutes": max(0, auto_sync_minutes),
        "supported_models": SUPPORTED_MODELS,
    }


def update_settings(
    api_key: str | None = None,
    model: str | None = None,
    google_sheet_url: str | None = None,
    auto_sync_minutes: int | None = None,
) -> dict:
    if not ENV_PATH.exists():
        ENV_PATH.write_text("# Cấu hình hệ thống AI Chatbot Kho\n", encoding="utf-8")

    if api_key is not None:
        cleaned_key = api_key.strip()
        set_key(str(ENV_PATH), "GEMINI_API_KEY", cleaned_key)
        os.environ["GEMINI_API_KEY"] = cleaned_key

    if model is not None and model in VALID_MODEL_IDS:
        set_key(str(ENV_PATH), "GEMINI_MODEL", model)
        os.environ["GEMINI_MODEL"] = model

    if google_sheet_url is not None:
        cleaned_url = google_sheet_url.strip()
        set_key(str(ENV_PATH), "GOOGLE_SHEET_URL", cleaned_url)
        os.environ["GOOGLE_SHEET_URL"] = cleaned_url

    if auto_sync_minutes is not None:
        val = str(max(0, int(auto_sync_minutes)))
        set_key(str(ENV_PATH), "AUTO_SYNC_MINUTES", val)
        os.environ["AUTO_SYNC_MINUTES"] = val

    return get_settings()
