from __future__ import annotations

import asyncio
import datetime as dt
import io
import ipaddress
import json
import os
import re
import socket
import subprocess
import sys
import tarfile
import tempfile
import threading
import time
from contextlib import asynccontextmanager
from pathlib import Path
from typing import Any
from urllib.parse import parse_qs, urlparse

import httpx
from fastapi import FastAPI, File, Form, HTTPException, Query, Request, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, JSONResponse, Response, StreamingResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel

from app.ai_agent import WarehouseAIAgent
from app.chat_history import ChatHistoryStore
from app.cloud_lan_bridge import pull_lan_snapshot_from_cloud, push_lan_snapshot_to_cloud
from app.daily_report_engine import ingest_phu_kho_report, looks_like_phu_kho_report, sync_phu_kho_reports_into_sqlite
from app.config import APP_VERSION, BASE_DIR, ENV_PATH, EXCEL_DIR, GSHEETS_DIR, SOP_DIR, ensure_directories, get_settings, reload_env, update_settings
from app.data_engine import WarehouseDataEngine
from app.doc_reader import SUPPORTED_DOC_EXTS
from app.drive_mirror import DriveMirrorEngine
from app.export_engine import export_markdown_tables_to_xlsx
from app.lan_publisher import get_host_lan_ip, publish_lan_server_info
from app.memory_engine import WarehouseMemoryEngine
from app.sap_connector import SapGuiConnector, load_sap_config, save_sap_config
from app.seed_sample_data import ensure_sample_data, generate_sample_excel, generate_sample_sops
from app.skill_registry import SkillRegistry
from app.sop_engine import SopKnowledgeEngine
from app.text_utils import strip_accents
from app.workspace_context import WorkspaceContextTracker

STATIC_DIR = BASE_DIR / "static"

data_engine = WarehouseDataEngine()
sop_engine = SopKnowledgeEngine()
sap_connector = SapGuiConnector()
memory_engine = WarehouseMemoryEngine()
workspace_tracker = WorkspaceContextTracker()
chat_history = ChatHistoryStore()
skill_registry = SkillRegistry()
drive_mirror = DriveMirrorEngine()
ai_agent = WarehouseAIAgent(
    data_engine=data_engine,
    sop_engine=sop_engine,
    sap_connector=sap_connector,
    memory_engine=memory_engine,
)
ai_agent.skill_registry = skill_registry

_bg_sync_task: asyncio.Task | None = None


def _has_office_lan() -> bool:
    if sys.platform != "win32":
        return False
    return Path(r"Z:\04-KHO").exists() or Path(r"\\172.18.100.60\working ddcvt\04-KHO").exists()


def _has_lan_hr_table() -> bool:
    try:
        conn = data_engine._connect(readonly=True)
        try:
            row = conn.execute(
                "SELECT 1 FROM sqlite_master WHERE type='table' AND name IN ('hr_nhan_su', 'lan_nhan_su_phong_kho')"
            ).fetchone()
            return row is not None
        finally:
            conn.close()
    except Exception:
        return False


async def _periodic_google_sheet_sync() -> None:
    """Tự động theo dõi thư mục data/excel (khi người dùng xuất file mới từ SAP) và đồng bộ Google Sheets định kỳ."""
    last_excel_signature: tuple[tuple[str, float, int], ...] | None = None

    def _compute_excel_sig() -> tuple[tuple[str, float, int], ...]:
        ensure_directories()
        files = sorted(
            [f for f in list(EXCEL_DIR.glob("*.xlsx")) + list(EXCEL_DIR.glob("*.csv")) if not f.name.startswith("~$")],
            key=lambda p: p.name.lower(),
        )
        return tuple((f.name, round(f.stat().st_mtime, 1), f.stat().st_size) for f in files)

    last_excel_signature = _compute_excel_sig()
    ticks = 0
    while True:
        await asyncio.sleep(4)
        ticks += 1
        # Tự động nạp ngay trong 4 giây khi có file Excel/CSV mới xuất từ SAP lưu vào thư mục data/excel (chỉ trên máy Windows cục bộ để tiết kiệm CPU trên Cloud 0.1 vCPU)
        if sys.platform == "win32":
            try:
                cur_sig = _compute_excel_sig()
                if cur_sig != last_excel_signature:
                    last_excel_signature = cur_sig
                    data_engine.reload_all_files()
            except Exception:
                pass

            # Kiểm tra thay đổi trên thư mục mạng LAN (172.18.100.60) mỗi ~60 giây (Zero-Lock, chỉ đọc lại khi mtime/size đổi)
            if ticks % 15 == 0:
                try:
                    await asyncio.to_thread(data_engine.sync_lan_folders, False)
                    await asyncio.to_thread(sop_engine.reload_if_changed)
                except Exception:
                    pass

        # Cầu nối tự động LAN <-> Cloud (AI_CloudCache) mỗi ~5 phút (75 * 4s = 300s)
        if ticks % 75 == 0:
            try:
                if _has_office_lan():
                    await asyncio.to_thread(push_lan_snapshot_to_cloud, data_engine, sop_engine, False)
                else:
                    need_force = not _has_lan_hr_table()
                    await asyncio.to_thread(pull_lan_snapshot_from_cloud, data_engine, sop_engine, need_force)
            except Exception:
                pass

        # Tự động đồng bộ gương 1 chiều ổ working <-> Google Drive KhoAI mỗi ~10 phút
        if ticks % 150 == 0:
            try:
                if _has_office_lan():
                    await asyncio.to_thread(drive_mirror.sync_now)
                else:
                    pulled = await asyncio.to_thread(drive_mirror.pull_from_drive_to_cache)
                    if pulled.get("ok"):
                        await asyncio.to_thread(sop_engine.reload_if_changed)
                        await asyncio.to_thread(data_engine.sync_lan_folders, False)
            except Exception:
                pass

        # Kiểm tra chu kỳ đồng bộ đa nguồn Google Sheets mỗi ~32 giây (tải song song & chỉ nạp lại khi SHA-256 thay đổi)
        if ticks % 8 == 0:
            settings = get_settings()
            minutes = settings.get("auto_sync_minutes", 5)
            if minutes > 0 and (ticks * 4) % max(60, minutes * 60) < 32:
                try:
                    await data_engine.sync_all_google_sheets(force_reload=False)
                    await asyncio.to_thread(memory_engine.pull_from_google_sheet)
                    await asyncio.to_thread(memory_engine.push_pending_to_sheet)
                except Exception:
                    pass


@asynccontextmanager
async def lifespan(app: FastAPI):
    global _bg_sync_task
    ensure_sample_data()
    data_engine.reload_all_files()
    data_engine.ingest_google_sheets_cache(force=False)
    memory_engine.sync_from_sheet_rows(data_engine.get_sheet_memory_rows())
    sop_engine.reload()
    skill_registry.ensure_builtin_skills()
    # Xuất địa chỉ LAN Server & bộ mở nhanh ra 04-KHO\KhoAI + đồng bộ LAN / Google Drive Cloud & Google Sheets bất đồng bộ
    async def _startup_drive_or_lan_sync() -> None:
        if _has_office_lan():
            await asyncio.to_thread(data_engine.sync_lan_folders, False)
            await asyncio.to_thread(sop_engine.reload_if_changed)
            await asyncio.to_thread(push_lan_snapshot_to_cloud, data_engine, sop_engine, False)
        else:
            # 1. Nạp ngay bản sao lưu nén từ AI_CloudCache (~0.3s -> có ngay Nhân sự + v_cham_cong_van_tay + 14 SOP/ISO)
            await asyncio.to_thread(pull_lan_snapshot_from_cloud, data_engine, sop_engine, False)
            await asyncio.to_thread(sync_phu_kho_reports_into_sqlite, data_engine, True)
            # 2. Sau đó mới đồng bộ nền Google Drive Cache (chỉ 3 thư mục thiết yếu)
            await asyncio.to_thread(drive_mirror.pull_from_drive_to_cache)
            await asyncio.to_thread(sop_engine.reload_if_changed)
            await asyncio.to_thread(data_engine.sync_lan_folders, False)

    asyncio.create_task(asyncio.to_thread(publish_lan_server_info, 8000))
    asyncio.create_task(asyncio.to_thread(ai_agent.warm_up))
    asyncio.create_task(_startup_drive_or_lan_sync())
    asyncio.create_task(data_engine.sync_all_google_sheets(False))
    asyncio.create_task(asyncio.to_thread(memory_engine.pull_from_google_sheet))
    asyncio.create_task(asyncio.to_thread(memory_engine.push_pending_to_sheet))
    _bg_sync_task = asyncio.create_task(_periodic_google_sheet_sync())
    workspace_tracker.start()
    try:
        yield
    finally:
        workspace_tracker.stop()
        if _bg_sync_task:
            _bg_sync_task.cancel()


app = FastAPI(
    title="AI Chatbot Bộ Phận Kho",
    description="Hệ thống Trợ lý AI tra cứu toàn diện Tồn kho, Phiếu nhập/xuất, Nhân sự & Quy trình SOP từ Excel và Google Sheets",
    version="2.3.0",
    lifespan=lifespan,
)

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)


def _get_access_pin() -> str:
    reload_env()
    return os.getenv("KHOAI_ACCESS_PIN", "").strip()


def _is_local_request(request: Request) -> bool:
    host = (request.client.host if request.client else "").strip().lower()
    xff = (request.headers.get("x-forwarded-for") or "").strip()
    if xff:
        return False
    return host in {"127.0.0.1", "::1", "localhost", "testclient"}


@app.middleware("http")
async def _mobile_pin_guard_middleware(request: Request, call_next):
    path = request.url.path
    if path.startswith("/api/") and not path.startswith("/api/auth/") and path not in {"/api/system/check-update", "/api/hr/daily-report/ingest"}:
        pin = _get_access_pin()
        if pin and not _is_local_request(request):
            provided = (request.headers.get("x-khoai-pin") or request.cookies.get("khoai_pin") or "").strip()
            if provided != pin:
                return JSONResponse(status_code=401, content={"detail": "Vui lòng nhập mã PIN Phòng Kho để truy cập KhoAI Mobile."})
    return await call_next(request)


# -------------------- SCHEMAS --------------------


class ChatRequest(BaseModel):
    message: str
    session_id: str = "default"
    model: str | None = None
    use_workspace_context: bool = True
    skill_slug: str | None = None


class SkillInstallGithubRequest(BaseModel):
    url: str
    name: str = ""


class ExcelExportRequest(BaseModel):
    title: str = "Bao_Cao_KhoAI"
    markdown: str


class PinVerifyRequest(BaseModel):
    pin: str


@app.get("/sw.js")
def service_worker_root():
    sw_path = STATIC_DIR / "sw.js"
    if not sw_path.exists():
        raise HTTPException(status_code=404, detail="sw.js not found")
    return FileResponse(sw_path, media_type="application/javascript", headers={"Service-Worker-Allowed": "/"})


@app.get("/api/auth/pin-status")
def pin_status_endpoint(request: Request) -> dict[str, Any]:
    pin = _get_access_pin()
    is_local = _is_local_request(request)
    provided = (request.headers.get("x-khoai-pin") or request.cookies.get("khoai_pin") or "").strip()
    authenticated = is_local or (not pin) or (provided == pin)
    return {
        "has_pin": bool(pin),
        "is_local": is_local,
        "pin_required": bool(pin and not is_local and not authenticated),
        "authenticated": authenticated,
    }


@app.post("/api/auth/verify-pin")
def verify_pin_endpoint(req: PinVerifyRequest) -> Response:
    pin = _get_access_pin()
    if not pin or req.pin.strip() == pin:
        resp = JSONResponse({"ok": True})
        if pin:
            resp.set_cookie(
                key="khoai_pin",
                value=pin,
                max_age=30 * 24 * 3600,
                httponly=True,
                samesite="lax",
            )
        return resp
    raise HTTPException(status_code=401, detail="Mã PIN không đúng, vui lòng thử lại.")


@app.post("/api/auth/set-pin")
def set_pin_endpoint(req: PinVerifyRequest, request: Request) -> dict[str, Any]:
    cur_pin = _get_access_pin()
    if not _is_local_request(request) and cur_pin:
        provided = (request.headers.get("x-khoai-pin") or request.cookies.get("khoai_pin") or "").strip()
        if provided != cur_pin:
            raise HTTPException(status_code=401, detail="Chỉ cho phép đổi mã PIN khi đã xác thực.")
    new_pin = req.pin.strip()
    from dotenv import set_key
    ENV_PATH.touch(exist_ok=True)
    set_key(str(ENV_PATH), "KHOAI_ACCESS_PIN", new_pin)
    os.environ["KHOAI_ACCESS_PIN"] = new_pin
    return {
        "ok": True,
        "has_pin": bool(new_pin),
        "message": "Đã bật khóa mã PIN bảo mật cho KhoAI Mobile!" if new_pin else "Đã tắt khóa mã PIN.",
    }


class ResetSessionRequest(BaseModel):
    session_id: str = "default"


class RenameSessionRequest(BaseModel):
    title: str


class GoogleSheetSyncRequest(BaseModel):
    sheet_url: str
    label: str = ""
    auto_sync_minutes: int | None = None


class GoogleSheetRemoveRequest(BaseModel):
    sheet_id: str


class SettingsUpdateRequest(BaseModel):
    api_key: str | None = None
    model: str | None = None
    google_sheet_url: str | None = None
    auto_sync_minutes: int | None = None


class SopCreateRequest(BaseModel):
    title: str
    content: str
    filename: str | None = None


class SapConfigUpdateRequest(BaseModel):
    enabled: bool | None = None
    auto_login: bool | None = None
    connection_name: str | None = None
    client: str | None = None
    username: str | None = None
    password: str | None = None
    language: str | None = None
    default_plant: str | None = None
    default_sloc: str | None = None
    date_format: str | None = None
    extra_allowed_tcodes: str | list[str] | None = None


class SapInspectRequest(BaseModel):
    tcode: str


class SapQueryRequest(BaseModel):
    tcode: str
    material: str = ""
    plant: str = ""
    storage_location: str = ""
    date_from: str = ""
    date_to: str = ""
    movement_type: str = ""
    max_rows: int = 200


class LanFolderAddRequest(BaseModel):
    path: str
    label: str = ""
    recent_only: bool = True


class LanFolderRemoveRequest(BaseModel):
    path: str


class MemoryCreateRequest(BaseModel):
    fact: str
    category: str = ""
    keywords: str = ""


class LearnGoogleSheetRequest(BaseModel):
    sheet_url: str
    label: str = ""
    note: str = ""


# -------------------- ENDPOINTS --------------------


@app.get("/api/memory")
def list_memory_endpoint() -> dict[str, Any]:
    return {"memories": memory_engine.list_memories(include_inactive=False)}


@app.post("/api/memory")
def create_memory_endpoint(req: MemoryCreateRequest) -> dict[str, Any]:
    if not req.fact.strip():
        raise HTTPException(status_code=400, detail="Nội dung ghi nhớ không được để trống.")
    return memory_engine.remember(fact=req.fact, category=req.category, keywords=req.keywords, push_async=False)


@app.delete("/api/memory/{mem_id}")
def delete_memory_endpoint(mem_id: str) -> dict[str, Any]:
    return memory_engine.delete_memory(mem_id)


@app.post("/api/memory/sync")
def sync_memory_endpoint() -> dict[str, Any]:
    pulled = memory_engine.pull_from_google_sheet()
    pushed = memory_engine.push_pending_to_sheet()
    return {"pulled_from_sheet": pulled, "pushed_to_sheet": pushed}


@app.post("/api/learn/google-sheet")
async def learn_google_sheet_endpoint(req: LearnGoogleSheetRequest) -> dict[str, Any]:
    """Quăng 1 link Google Sheet bất kỳ vào -> tự lưu trữ, nạp SQLite, AI tự đọc & hiểu nội dung rồi ghi nhớ vào AI_TriThuc."""
    try:
        res = await data_engine.sync_from_google_sheet(req.sheet_url, label=req.label)
        slug_label = res.get("label") or req.label or res.get("sheet_id", "")[:10]
        asyncio.create_task(
            asyncio.to_thread(
                data_engine.push_source_to_registry,
                str(res.get("sheet_id") or ""),
                slug_label,
                req.sheet_url,
            )
        )
        src_marker = f"Google Sheets: {slug_label}"
        matched_tables = [t["table_name"] for t in data_engine.get_catalog() if t["source_file"] == src_marker]
        analysis = await asyncio.to_thread(
            ai_agent.analyze_and_learn_tables,
            slug_label,
            matched_tables,
            req.note,
        )
        return {
            "message": f"Đã nạp & tự học thành công Google Sheet '{slug_label}' ({len(matched_tables)} bảng)!",
            "sync": res,
            "analysis": analysis,
        }
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    except RuntimeError as exc:
        raise HTTPException(status_code=422, detail=str(exc)) from exc
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"Lỗi nạp tự học Google Sheet: {exc}") from exc


@app.post("/api/learn/upload-file")
async def learn_upload_file_endpoint(
    file: UploadFile = File(...),
    note: str = Form(default=""),
) -> dict[str, Any]:
    """Thả bất kỳ file Excel (.xlsx/.csv) hoặc tài liệu (.docx/.md/.txt) -> tự lưu trữ & AI tự hiểu nội dung."""
    ensure_directories()
    if not file.filename:
        raise HTTPException(status_code=400, detail="Không xác định được tên file tải lên.")
    safe_name = Path(file.filename).name
    ext = Path(safe_name).suffix.lower()
    content = await file.read()

    if ext in {".xlsx", ".csv"}:
        target = EXCEL_DIR / safe_name
        target.write_bytes(content)
        shared_saved = False
        try:
            lan_shared_dir = Path(r"\\172.18.100.60\working ddcvt\04-KHO\KhoAI\DATA_BO_SUNG")
            if lan_shared_dir.parent.exists():
                lan_shared_dir.mkdir(parents=True, exist_ok=True)
                (lan_shared_dir / safe_name).write_bytes(content)
                shared_saved = True
        except Exception:
            pass
        data_engine.reload_all_files()
        matched_tables = [t["table_name"] for t in data_engine.get_catalog() if t["source_file"] == safe_name]
        analysis = await asyncio.to_thread(
            ai_agent.analyze_and_learn_tables,
            safe_name,
            matched_tables,
            note,
        )
        shared_note = " & đã chép lên thư mục chung LAN (DATA_BO_SUNG) cho mọi máy cùng nhận!" if shared_saved else ""
        return {
            "message": f"Đã lưu trữ & AI tự học xong file '{safe_name}' ({len(matched_tables)} bảng){shared_note}",
            "filename": safe_name,
            "shared_to_lan": shared_saved,
            "analysis": analysis,
        }

    if ext in SUPPORTED_DOC_EXTS:
        target = SOP_DIR / safe_name
        target.write_bytes(content)
        shared_saved = False
        try:
            lan_shared_dir = Path(r"\\172.18.100.60\working ddcvt\04-KHO\KhoAI\DATA_BO_SUNG")
            if lan_shared_dir.parent.exists():
                lan_shared_dir.mkdir(parents=True, exist_ok=True)
                (lan_shared_dir / safe_name).write_bytes(content)
                shared_saved = True
        except Exception:
            pass
        await asyncio.to_thread(sop_engine.reload)
        doc_info = await asyncio.to_thread(sop_engine.get_document_content, safe_name)
        snippet = (doc_info.get("content") or "")[:600].replace("\n", " ")
        fact = f"[Tài liệu: {safe_name}] {doc_info.get('title', safe_name)} — {note.strip() or snippet[:220]}"
        mem = memory_engine.remember(fact=fact, category="Quy tắc kho", source_message=f"Tải tài liệu {safe_name}", push_async=True)
        shared_note = " & đã chép lên thư mục chung LAN (DATA_BO_SUNG) cho mọi máy cùng đọc!" if shared_saved else ""
        return {
            "message": f"Đã đọc & nạp tài liệu '{safe_name}' vào Kho Tri thức{shared_note}",
            "filename": safe_name,
            "shared_to_lan": shared_saved,
            "analysis": {
                "source_name": safe_name,
                "tables_analyzed": 1,
                "summary": fact,
                "suggested_questions": [f"Tóm tắt nội dung chính trong tài liệu {safe_name}"],
                "memory": mem.get("record"),
            },
        }

    raise HTTPException(
        status_code=400,
        detail="Hỗ trợ file Excel (.xlsx, .csv), PDF (.pdf kể cả bản scan), Word (.docx), PowerPoint (.pptx), Văn bản (.txt, .md) và Ảnh chứng từ (.png, .jpg, .webp).",
    )


@app.get("/api/health")
def health_check() -> dict[str, Any]:
    settings = get_settings()
    lan_ip = get_host_lan_ip()
    return {
        "status": "ok",
        "lan_ip": lan_ip,
        "lan_url": f"http://{lan_ip}:8000",
        "has_api_key": settings["has_api_key"],
        "masked_api_key": settings["masked_api_key"],
        "model": settings["model"],
        "supported_models": settings["supported_models"],
        "google_sheet_url": settings["google_sheet_url"],
        "auto_sync_minutes": settings["auto_sync_minutes"],
        "last_sync_at": data_engine.last_sync_at,
    }


@app.get("/api/network-info")
def network_info_endpoint() -> dict[str, Any]:
    return publish_lan_server_info(port=8000)


@app.get("/api/dashboard")
def get_dashboard() -> dict[str, Any]:
    sops = sop_engine.list_documents()
    summary = data_engine.get_dashboard_summary(sop_count=len(sops))
    catalog = data_engine.get_catalog()
    files = data_engine.list_excel_files()
    gsheets = data_engine.get_google_sheets_config()
    settings = get_settings()
    return {
        "summary": summary,
        "catalog": catalog,
        "files": files,
        "google_sheets": gsheets,
        "sops": sops,
        "ai_status": {
            "has_api_key": settings["has_api_key"],
            "masked_api_key": settings["masked_api_key"],
            "model": settings["model"],
            "google_sheet_url": settings["google_sheet_url"],
            "auto_sync_minutes": settings["auto_sync_minutes"],
        },
    }


@app.get("/api/workspace/context")
async def get_workspace_context_endpoint() -> dict[str, Any]:
    return await asyncio.to_thread(
        workspace_tracker.get_context,
        data_engine,
        sop_engine,
        False,
    )


def _hydrate_session_if_needed(session_id: str) -> None:
    """Nạp lại ngữ cảnh hội thoại đã lưu từ SQLite vào bộ nhớ RAM của AI Agent nếu phiên chưa có trong RAM (< 0.001ms lượt 2+)."""
    try:
        if ai_agent.session_history_text.get(session_id):
            return
        saved = chat_history.get_session(session_id)
        if saved and saved.get("messages") and hasattr(ai_agent, "hydrate_session"):
            ai_agent.hydrate_session(session_id, saved["messages"])
    except Exception:
        pass


def _should_read_excel_selection(msg: str) -> bool:
    if workspace_tracker.get_last_app_type() != "excel":
        return False
    try:
        return bool(ai_agent._is_workspace_context_query(strip_accents(msg)))
    except Exception:
        return False


@app.post("/api/chat")
async def chat_endpoint(req: ChatRequest) -> dict[str, Any]:
    msg = req.message.strip()
    if not msg:
        raise HTTPException(status_code=400, detail="Nội dung tin nhắn không được để trống.")
    sid = req.session_id.strip() or "default"
    _hydrate_session_if_needed(sid)
    need_excel = req.use_workspace_context and _should_read_excel_selection(msg)
    ws_ctx = (
        await asyncio.to_thread(workspace_tracker.get_context, data_engine, sop_engine, need_excel)
        if req.use_workspace_context
        else None
    )
    res = await asyncio.to_thread(
        ai_agent.chat,
        message=msg,
        session_id=sid,
        model_override=req.model,
        workspace_context=ws_ctx,
        skill_slug=req.skill_slug,
    )
    try:
        res_traces = res.get("tool_traces") or res.get("traces") or []
        res_elapsed_sec = res.get("elapsed_sec")
        if res_elapsed_sec is None and res.get("elapsed_ms") is not None:
            res_elapsed_sec = round(float(res["elapsed_ms"]) / 1000.0, 2)
        chat_history.append_turn(
            session_id=sid,
            user_text=msg,
            assistant_text=str(res.get("answer") or ""),
            meta={
                "model": res.get("model"),
                "mode": res.get("mode"),
                "traces": res_traces,
                "tool_traces": res_traces,
                "elapsed_sec": res_elapsed_sec,
                "elapsed_ms": res.get("elapsed_ms"),
                "suggested_followups": res.get("suggested_followups") or [],
            },
        )
    except Exception:
        pass
    return res


@app.post("/api/chat/stream")
async def chat_stream_endpoint(req: ChatRequest):
    msg = req.message.strip()
    if not msg:
        raise HTTPException(status_code=400, detail="Nội dung tin nhắn không được để trống.")
    sid = req.session_id.strip() or "default"
    _hydrate_session_if_needed(sid)
    need_excel = req.use_workspace_context and _should_read_excel_selection(msg)
    ws_ctx = (
        await asyncio.to_thread(workspace_tracker.get_context, data_engine, sop_engine, need_excel)
        if req.use_workspace_context
        else None
    )

    def event_gen():
        streamed_parts: list[str] = []
        streamed_traces: list[dict[str, Any]] = []
        saved_turn = False
        try:
            for evt in ai_agent.chat_stream(
                message=msg,
                session_id=sid,
                model_override=req.model,
                workspace_context=ws_ctx,
                skill_slug=req.skill_slug,
            ):
                if isinstance(evt, dict):
                    evt_type = evt.get("type")
                    if evt_type == "delta":
                        streamed_parts.append(str(evt.get("text") or ""))
                    elif evt_type == "replace":
                        streamed_parts = [str(evt.get("text") or "")]
                    elif evt_type == "trace" and isinstance(evt.get("trace"), dict):
                        streamed_traces.append(evt["trace"])
                    elif evt_type == "done":
                        full_answer = str(evt.get("answer") or "".join(streamed_parts)).strip()
                        all_traces = evt.get("tool_traces") or evt.get("traces") or streamed_traces
                        elapsed_sec = evt.get("elapsed_sec")
                        if elapsed_sec is None and evt.get("elapsed_ms") is not None:
                            elapsed_sec = round(float(evt["elapsed_ms"]) / 1000.0, 2)
                        try:
                            chat_history.append_turn(
                                session_id=sid,
                                user_text=msg,
                                assistant_text=full_answer,
                                meta={
                                    "model": evt.get("model"),
                                    "mode": evt.get("mode"),
                                    "traces": all_traces,
                                    "tool_traces": all_traces,
                                    "elapsed_sec": elapsed_sec,
                                    "elapsed_ms": evt.get("elapsed_ms"),
                                    "suggested_followups": evt.get("suggested_followups") or [],
                                },
                            )
                            saved_turn = True
                        except Exception:
                            pass
                yield json.dumps(evt, ensure_ascii=False, default=str) + "\n"
        finally:
            if not saved_turn:
                partial = "".join(streamed_parts).strip()
                if partial:
                    try:
                        chat_history.append_turn(
                            session_id=sid,
                            user_text=msg,
                            assistant_text=partial,
                            meta={
                                "traces": streamed_traces,
                                "tool_traces": streamed_traces,
                                "partial": True,
                            },
                        )
                    except Exception:
                        pass

    return StreamingResponse(event_gen(), media_type="application/x-ndjson")


@app.get("/api/history/sessions")
def list_history_sessions(
    q: str = Query(default=""),
    limit: int = Query(default=60, ge=1, le=200),
) -> dict[str, Any]:
    return {"sessions": chat_history.list_sessions(query=q, limit=limit)}


@app.get("/api/history/sessions/{session_id}")
def get_history_session(session_id: str) -> dict[str, Any]:
    sess = chat_history.get_session(session_id)
    if sess is None:
        raise HTTPException(status_code=404, detail=f"Không tìm thấy phiên hội thoại '{session_id}'.")
    return sess


@app.patch("/api/history/sessions/{session_id}")
def rename_history_session(session_id: str, req: RenameSessionRequest) -> dict[str, Any]:
    title = req.title.strip()
    if not title:
        raise HTTPException(status_code=400, detail="Tiêu đề không được để trống.")
    ok = chat_history.rename_session(session_id, title)
    if not ok:
        raise HTTPException(status_code=404, detail=f"Không tìm thấy phiên hội thoại '{session_id}'.")
    return {"ok": True, "session_id": session_id, "title": title}


@app.delete("/api/history/sessions/{session_id}")
def delete_history_session(session_id: str) -> dict[str, Any]:
    ok = chat_history.delete_session(session_id)
    if hasattr(ai_agent, "clear_session"):
        ai_agent.clear_session(session_id)
    else:
        ai_agent.reset_session(session_id)
    return {"ok": ok, "session_id": session_id}


_LAN_RELEASE_DIR = Path(r"\\172.18.100.60\working ddcvt\04-KHO\KhoAI\releases")
_GITHUB_VERSION_URL = "https://raw.githubusercontent.com/KADAIDUNG/KhoAI/main/releases/version.json"
_GITHUB_ZIP_URL = "https://raw.githubusercontent.com/KADAIDUNG/KhoAI/main/releases/KhoAI_Portable.zip"


def _parse_semver(ver: str) -> tuple[int, ...]:
    nums = [int(x) for x in str(ver or "0").strip().lstrip("vV").split(".") if x.isdigit()]
    return tuple(nums) if nums else (0,)


def _check_latest_version_sync() -> dict[str, Any]:
    checked_at = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    latest_ver = APP_VERSION
    notes = ""
    source = "local"

    # 1. Ưu tiên kiểm tra cực nhanh từ thư mục mạng LAN nội bộ
    try:
        lan_ver_file = _LAN_RELEASE_DIR / "version.json"
        if lan_ver_file.exists():
            data = json.loads(lan_ver_file.read_text(encoding="utf-8"))
            if isinstance(data, dict) and data.get("version"):
                latest_ver = str(data["version"]).strip()
                notes = str(data.get("notes") or "").strip()
                source = "lan"
    except Exception:
        pass

    # 2. Fallback sang GitHub Raw nếu chưa lấy được từ LAN
    if source == "local":
        try:
            r = httpx.get(_GITHUB_VERSION_URL, timeout=4.0, follow_redirects=True)
            if r.status_code == 200:
                data = r.json()
                if isinstance(data, dict) and data.get("version"):
                    latest_ver = str(data["version"]).strip()
                    notes = str(data.get("notes") or "").strip()
                    source = "github"
        except Exception:
            pass

    has_update = _parse_semver(latest_ver) > _parse_semver(APP_VERSION)
    return {
        "current_version": APP_VERSION,
        "latest_version": latest_ver,
        "has_update": has_update,
        "notes": notes,
        "source": source,
        "checked_at": checked_at,
    }


@app.get("/api/system/check-update")
async def check_system_update_endpoint() -> dict[str, Any]:
    return await asyncio.to_thread(_check_latest_version_sync)


_GITHUB_TARBALL_URL = "https://codeload.github.com/KADAIDUNG/KhoAI/tar.gz/refs/heads/main"


def _apply_cloud_hot_update_sync() -> dict[str, Any]:
    """Kích hoạt cập nhật không gián đoạn trên Render qua Deploy Hook (0 MB RAM, không treo container 512MB) hoặc tải luồng ra đĩa tạm nếu không có Deploy Hook."""
    hook_url = os.environ.get("RENDER_DEPLOY_HOOK_URL", "").strip()
    if hook_url:
        resp_hook = httpx.post(hook_url, timeout=12.0, follow_redirects=True)
        if resp_hook.status_code < 400:
            return {
                "ok": True,
                "is_cloud": True,
                "restarting": True,
                "reload_after_ms": 55000,
                "message": "Đã kích hoạt Render tự động cập nhật bản mới nhất từ GitHub (không gián đoạn)! Trang sẽ tự làm mới sau ~55 giây...",
            }

    tmp_tar = Path(tempfile.gettempdir()) / "khoai_cloud_update.tar.gz"
    with httpx.stream("GET", _GITHUB_TARBALL_URL, timeout=45.0, follow_redirects=True) as resp:
        if resp.status_code != 200:
            raise RuntimeError(f"Không tải được mã nguồn mới từ GitHub (HTTP {resp.status_code}).")
        with tmp_tar.open("wb") as out_f:
            for chunk in resp.iter_bytes(chunk_size=1024 * 128):
                out_f.write(chunk)

    base_resolved = BASE_DIR.resolve()
    allowed_prefixes = ("app/", "static/")
    allowed_exact = {"data/google_sheets.json"}
    updated_files = 0

    try:
        with tarfile.open(tmp_tar, mode="r:gz") as tf:
            for member in tf.getmembers():
                if not member.isfile():
                    continue
                parts = member.name.split("/", 1)
                if len(parts) < 2:
                    continue
                rel_path = parts[1].lstrip("/")
                if not (rel_path.startswith(allowed_prefixes) or rel_path in allowed_exact):
                    continue
                target_path = (base_resolved / rel_path).resolve()
                if base_resolved not in target_path.parents:
                    continue
                src_f = tf.extractfile(member)
                if src_f is None:
                    continue
                target_path.parent.mkdir(parents=True, exist_ok=True)
                target_path.write_bytes(src_f.read())
                updated_files += 1
    finally:
        try:
            tmp_tar.unlink(missing_ok=True)
        except Exception:
            pass

    if updated_files == 0:
        raise RuntimeError("Không tìm thấy tệp cập nhật hợp lệ trong gói tải về từ GitHub.")

    def _delayed_exit() -> None:
        time.sleep(0.8)
        os._exit(0)

    threading.Thread(target=_delayed_exit, daemon=True).start()
    return {
        "ok": True,
        "is_cloud": True,
        "restarting": True,
        "reload_after_ms": 3500,
        "updated_files": updated_files,
        "message": "Đã cập nhật bản Cloud/Mobile mới nhất từ GitHub! Trang sẽ tự làm mới sau 3 giây...",
    }


@app.post("/api/system/apply-update")
async def apply_system_update_endpoint() -> dict[str, Any]:
    if not getattr(sys, "frozen", False):
        if sys.platform != "win32":
            try:
                return await asyncio.to_thread(_apply_cloud_hot_update_sync)
            except Exception as exc:
                return {
                    "ok": False,
                    "is_cloud": True,
                    "message": f"Cập nhật Cloud thất bại: {exc}",
                }
        return {
            "ok": False,
            "is_frozen": False,
            "message": "KhoAI đang chạy từ mã nguồn Python (chế độ phát triển). Vui lòng chạy git pull hoặc dùng bản KhoAI.exe đóng gói để tự động cập nhật.",
        }

    app_dir = str(BASE_DIR)
    exe_path = str(Path(sys.executable).resolve())
    lan_zip = str(_LAN_RELEASE_DIR / "KhoAI_Portable.zip")
    ps_script = Path(tempfile.gettempdir()) / "khoai_auto_updater.ps1"
    ps_content = f"""$ErrorActionPreference = 'Stop'
Start-Sleep -Seconds 2
$appDir = '{app_dir}'
$exePath = '{exe_path}'
$lanZip = '{lan_zip}'
$ghZip = '{_GITHUB_ZIP_URL}'
$tmpZip = Join-Path $env:TEMP 'KhoAI_Portable_Update.zip'
$tmpExt = Join-Path $env:TEMP 'KhoAI_Update_Extract'
if (Test-Path $lanZip) {{
    Copy-Item -Path $lanZip -Destination $tmpZip -Force
}} else {{
    Invoke-WebRequest -Uri $ghZip -OutFile $tmpZip -UseBasicParsing -TimeoutSec 120
}}
if (Test-Path $tmpExt) {{ Remove-Item -Path $tmpExt -Recurse -Force }}
Expand-Archive -Path $tmpZip -DestinationPath $tmpExt -Force
$srcRoot = $tmpExt
if (Test-Path (Join-Path $tmpExt 'KhoAI')) {{ $srcRoot = Join-Path $tmpExt 'KhoAI' }}
elseif (Test-Path (Join-Path $tmpExt 'KhoAI_Portable')) {{ $srcRoot = Join-Path $tmpExt 'KhoAI_Portable' }}
Stop-Process -Name 'KhoAI' -Force -ErrorAction SilentlyContinue
Start-Sleep -Seconds 1
Get-ChildItem -Path $srcRoot -Force | Where-Object {{ $_.Name -notin @('data', '.env') }} | ForEach-Object {{
    Copy-Item -Path $_.FullName -Destination $appDir -Recurse -Force
}}
if (Test-Path $exePath) {{ Start-Process -FilePath $exePath -WorkingDirectory $appDir }}
"""
    ps_script.write_text(ps_content, encoding="utf-8")
    creation_flags = getattr(subprocess, "DETACHED_PROCESS", 0x00000008) | getattr(subprocess, "CREATE_NEW_PROCESS_GROUP", 0x00000200)
    subprocess.Popen(
        ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-WindowStyle", "Hidden", "-File", str(ps_script)],
        creationflags=creation_flags,
        close_fds=True,
    )
    threading.Timer(1.2, lambda: os._exit(0)).start()
    return {
        "ok": True,
        "is_frozen": True,
        "message": "Đang tải bản cập nhật KhoAI mới nhất và tự động khởi động lại...",
    }


@app.get("/api/skills")
def list_skills_endpoint() -> dict[str, Any]:
    return {"skills": skill_registry.list_skills()}


@app.post("/api/skills/install-github")
async def install_github_skill_endpoint(req: SkillInstallGithubRequest) -> dict[str, Any]:
    url = req.url.strip()
    if not url:
        raise HTTPException(status_code=400, detail="Vui lòng dán đường dẫn GitHub SKILL.md hợp lệ.")
    try:
        skill = await asyncio.to_thread(skill_registry.install_from_github, url, req.name.strip())
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    except Exception as exc:
        raise HTTPException(status_code=400, detail=f"Không thể cài Skill từ GitHub: {exc}") from exc
    return {
        "ok": True,
        "skill": skill,
        "message": f"Đã cài đặt Skill '{skill.get('name', '')}' ({skill.get('slash', '')}) thành công!",
    }


@app.delete("/api/skills/{slug}")
def delete_skill_endpoint(slug: str) -> dict[str, Any]:
    ok = skill_registry.delete_skill(slug)
    if not ok:
        raise HTTPException(status_code=404, detail=f"Không tìm thấy hoặc không thể xóa Skill '{slug}'.")
    return {"ok": True, "slug": slug}


@app.post("/api/export/excel")
async def export_excel_endpoint(req: ExcelExportRequest) -> Response:
    if not req.markdown.strip():
        raise HTTPException(status_code=400, detail="Nội dung báo cáo trống, không có dữ liệu để xuất Excel.")
    xlsx_bytes = await asyncio.to_thread(export_markdown_tables_to_xlsx, req.markdown, req.title)
    safe_base = re.sub(r"[^A-Za-z0-9_-]+", "_", strip_accents(req.title or "Bao_Cao_KhoAI")).strip("_")[:60] or "Bao_Cao_KhoAI"
    return Response(
        content=xlsx_bytes,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{safe_base}.xlsx"'},
    )


def _compute_daily_briefing_sync() -> dict[str, Any]:
    latest_tx: dict[str, Any] = {"date": "", "tx_count": 0, "active_warehouses": []}
    pending_deliveries = 0
    top_gas_debts: list[dict[str, Any]] = []
    latest_attendance: dict[str, Any] = {"date": "", "staff_count": 0}

    conn = data_engine._connect(readonly=True)
    try:
        try:
            row_dt = conn.execute(
                "SELECT MAX(ngay) AS max_d FROM v_giao_dich WHERE is_main = 1 AND ngay IS NOT NULL AND TRIM(ngay) != ''"
            ).fetchone()
            max_d = str(row_dt["max_d"] or "").strip() if row_dt else ""
            if max_d:
                agg_r = conn.execute(
                    "SELECT COUNT(*) AS cnt FROM v_giao_dich WHERE is_main = 1 AND ngay = ?",
                    (max_d,),
                ).fetchone()
                wh_rows = conn.execute(
                    "SELECT DISTINCT kho FROM v_giao_dich WHERE is_main = 1 AND ngay = ? AND kho IS NOT NULL ORDER BY kho",
                    (max_d,),
                ).fetchall()
                latest_tx = {
                    "date": max_d,
                    "tx_count": int(agg_r["cnt"]) if agg_r else 0,
                    "active_warehouses": [str(r["kho"]) for r in wh_rows],
                }
        except Exception:
            pass

        try:
            pd_r = conn.execute(
                "SELECT COUNT(*) AS cnt FROM v_ke_hoach_giao_hang WHERE COALESCE(sl_con_lai, 0) > 0"
            ).fetchone()
            pending_deliveries = int(pd_r["cnt"]) if pd_r else 0
        except Exception:
            pass

        try:
            gd_rows = conn.execute(
                """
                SELECT loai_khi, ROUND(cong_no, 2) AS cong_no
                FROM v_cong_no_vo_khi
                WHERE vn_norm(thang_nam) = 'tong' AND COALESCE(cong_no, 0) > 0
                ORDER BY cong_no DESC
                LIMIT 3
                """
            ).fetchall()
            top_gas_debts = [
                {"loai_khi": str(r["loai_khi"]), "cong_no": float(r["cong_no"])}
                for r in gd_rows
            ]
        except Exception:
            pass

        try:
            att_d = conn.execute(
                "SELECT MAX(ngay) AS max_d FROM v_cham_cong_van_tay WHERE ngay IS NOT NULL AND TRIM(ngay) != ''"
            ).fetchone()
            max_att = str(att_d["max_d"] or "").strip() if att_d else ""
            if max_att:
                att_cnt = conn.execute(
                    "SELECT COUNT(DISTINCT ma_nv) AS cnt FROM v_cham_cong_van_tay WHERE ngay = ?",
                    (max_att,),
                ).fetchone()
                latest_attendance = {
                    "date": max_att,
                    "staff_count": int(att_cnt["cnt"]) if att_cnt else 0,
                }
        except Exception:
            pass
    finally:
        conn.close()

    return {
        "latest_tx_date": latest_tx,
        "pending_deliveries": pending_deliveries,
        "top_gas_debts": top_gas_debts,
        "latest_attendance_date": latest_attendance,
        "skills_count": len(skill_registry.list_skills()),
    }


@app.get("/api/briefing/daily")
async def daily_briefing_endpoint() -> dict[str, Any]:
    return await asyncio.to_thread(_compute_daily_briefing_sync)


@app.get("/api/drive-mirror/status")
def drive_mirror_status_endpoint() -> dict[str, Any]:
    return drive_mirror.get_status()


@app.post("/api/drive-mirror/sync")
async def drive_mirror_sync_endpoint() -> dict[str, Any]:
    return await asyncio.to_thread(drive_mirror.sync_now)


_MAX_MEDIA_PROXY_BYTES = 25 * 1024 * 1024  # 25 MB


def _is_forbidden_ip(ip_str: str) -> bool:
    try:
        ip_obj = ipaddress.ip_address(ip_str.strip("[]"))
    except ValueError:
        return False
    return (
        ip_obj.is_private
        or ip_obj.is_loopback
        or ip_obj.is_link_local
        or ip_obj.is_multicast
        or ip_obj.is_reserved
        or ip_obj.is_unspecified
    )


def _validate_public_media_url(raw_url: str, resolve_dns: bool = True) -> str:
    """Chặn tuyệt đối SSRF: chỉ cho phép http/https tới máy chủ công khai, chặn localhost & mọi dải IP nội bộ/LAN."""
    url = str(raw_url or "").strip()
    if not url:
        raise HTTPException(status_code=400, detail="Thiếu tham số url.")
    parsed = urlparse(url)
    if parsed.scheme.lower() not in {"http", "https"}:
        raise HTTPException(status_code=400, detail="Chỉ hỗ trợ giao thức http/https.")
    host = (parsed.hostname or "").strip().lower()
    if not host:
        raise HTTPException(status_code=400, detail="URL không có tên miền hợp lệ.")
    if host in {"localhost", "0.0.0.0"} or host.endswith((".localhost", ".local", ".internal")):
        raise HTTPException(status_code=403, detail="Từ chối truy cập địa chỉ nội bộ (SSRF protection).")
    if _is_forbidden_ip(host):
        raise HTTPException(status_code=403, detail="Từ chối truy cập địa chỉ IP nội bộ/LAN (SSRF protection).")
    if resolve_dns:
        try:
            infos = socket.getaddrinfo(host, None)
            for info in infos:
                addr = info[4][0]
                if _is_forbidden_ip(addr):
                    raise HTTPException(status_code=403, detail="Tên miền trỏ về IP nội bộ/LAN bị chặn (SSRF protection).")
        except HTTPException:
            raise
        except socket.gaierror:
            pass
    return url


def _extract_gdrive_file_id(url: str) -> str | None:
    parsed = urlparse(url)
    host = (parsed.hostname or "").lower()
    if "drive.google.com" not in host:
        return None
    m = re.search(r"/file/d/([A-Za-z0-9_-]{10,})", parsed.path)
    if m:
        return m.group(1)
    qs = parse_qs(parsed.query)
    if qs.get("id") and re.fullmatch(r"[A-Za-z0-9_-]{10,}", qs["id"][0]):
        return qs["id"][0]
    return None


def _fetch_media_bytes_sync(url: str) -> tuple[bytes, str, str]:
    """Tải nội dung ảnh/PDF công khai (hỗ trợ Google Drive, postimg.cc, hotlink-free, tối đa 25MB)."""
    _validate_public_media_url(url, resolve_dns=True)
    gdrive_id = _extract_gdrive_file_id(url)
    candidates: list[str] = (
        [
            f"https://lh3.googleusercontent.com/d/{gdrive_id}",
            f"https://drive.google.com/uc?export=download&id={gdrive_id}",
        ]
        if gdrive_id
        else [url]
    )

    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36",
        "Accept": "image/avif,image/webp,image/apng,image/*,application/pdf,*/*;q=0.8",
    }

    last_err = "Không tải được tệp media."
    with httpx.Client(follow_redirects=True, timeout=20.0, headers=headers) as client:
        for cand in candidates:
            _validate_public_media_url(cand, resolve_dns=True)
            try:
                with client.stream("GET", cand) as resp:
                    _validate_public_media_url(str(resp.url), resolve_dns=True)
                    if resp.status_code != 200:
                        last_err = f"HTTP {resp.status_code}"
                        continue
                    ctype = (resp.headers.get("content-type") or "").split(";")[0].strip().lower()
                    buf = bytearray()
                    for chunk in resp.iter_bytes(65536):
                        buf.extend(chunk)
                        if len(buf) > _MAX_MEDIA_PROXY_BYTES:
                            raise HTTPException(status_code=413, detail="Tệp vượt quá giới hạn 25 MB.")
                    raw = bytes(buf)

                    # Nếu là trang gallery postimg.cc (HTML) -> trích xuất link ảnh gốc og:image (i.postimg.cc)
                    if "text/html" in ctype and (urlparse(cand).hostname or "").lower() in {"postimg.cc", "www.postimg.cc"}:
                        html_txt = raw.decode("utf-8", errors="ignore")
                        m_og = re.search(r'<meta[^>]+property=["\']og:image["\'][^>]+content=["\']([^"\']+)["\']', html_txt, flags=re.IGNORECASE)
                        if not m_og:
                            m_og = re.search(r'<meta[^>]+content=["\']([^"\']+)["\'][^>]+property=["\']og:image["\']', html_txt, flags=re.IGNORECASE)
                        if m_og:
                            direct_img = m_og.group(1).strip()
                            _validate_public_media_url(direct_img, resolve_dns=True)
                            with client.stream("GET", direct_img) as resp2:
                                _validate_public_media_url(str(resp2.url), resolve_dns=True)
                                if resp2.status_code == 200:
                                    ctype2 = (resp2.headers.get("content-type") or "image/jpeg").split(";")[0].strip().lower()
                                    buf2 = bytearray()
                                    for ch2 in resp2.iter_bytes(65536):
                                        buf2.extend(ch2)
                                        if len(buf2) > _MAX_MEDIA_PROXY_BYTES:
                                            raise HTTPException(status_code=413, detail="Tệp vượt quá giới hạn 25 MB.")
                                    fname2 = Path(urlparse(direct_img).path).name or "image.jpg"
                                    return bytes(buf2), ctype2 or "image/jpeg", fname2

                    # Nếu Google Drive trả về HTML cảnh báo/preview ở link đầu tiên -> thử link dự phòng
                    if gdrive_id and "text/html" in ctype and cand != candidates[-1]:
                        continue

                    if not ctype or ctype == "application/octet-stream":
                        path_low = urlparse(str(resp.url)).path.lower()
                        if path_low.endswith(".pdf"):
                            ctype = "application/pdf"
                        elif path_low.endswith(".png"):
                            ctype = "image/png"
                        elif path_low.endswith(".webp"):
                            ctype = "image/webp"
                        else:
                            ctype = "image/jpeg"

                    fname = Path(urlparse(str(resp.url)).path).name or (f"gdrive_{gdrive_id}.jpg" if gdrive_id else "media_file")
                    if "." not in fname:
                        ext_map = {"image/png": ".png", "image/webp": ".webp", "image/gif": ".gif", "application/pdf": ".pdf"}
                        fname += ext_map.get(ctype, ".jpg")
                    return raw, ctype, fname
            except HTTPException:
                raise
            except Exception as exc:
                last_err = str(exc)

    raise HTTPException(status_code=502, detail=f"Không thể tải media từ liên kết nguồn ({last_err}).")


@app.get("/api/media/proxy")
async def media_proxy_endpoint(
    url: str = Query(...),
    download: bool = Query(default=False),
) -> Response:
    data, content_type, fname = await asyncio.to_thread(_fetch_media_bytes_sync, url)
    safe_fn = re.sub(r"[^A-Za-z0-9._-]+", "_", fname).strip("_")[:80] or "media_file.jpg"
    resp_headers = {"Cache-Control": "public, max-age=3600"}
    if download:
        resp_headers["Content-Disposition"] = f'attachment; filename="{safe_fn}"'
    return Response(content=data, media_type=content_type, headers=resp_headers)


@app.post("/api/chat/reset")
def reset_chat_endpoint(req: ResetSessionRequest) -> dict[str, Any]:
    ai_agent.reset_session(req.session_id.strip() or "default")
    return {"status": "reset", "session_id": req.session_id}


@app.get("/api/data/files")
def list_data_files() -> dict[str, Any]:
    return {
        "files": data_engine.list_excel_files(),
        "catalog": data_engine.get_catalog(),
        "last_sync_at": data_engine.last_sync_at,
    }


@app.get("/api/data/table/{table_name}")
def preview_data_table(
    table_name: str,
    search: str = Query(default=""),
    limit: int = Query(default=100, ge=1, le=500),
) -> dict[str, Any]:
    try:
        return data_engine.preview_table(table_name=table_name, search=search, limit=limit)
    except ValueError as exc:
        raise HTTPException(status_code=404, detail=str(exc)) from exc


@app.post("/api/data/upload-excel")
async def upload_excel_file(
    file: UploadFile = File(...),
    replace_existing: bool = Form(default=False),
) -> dict[str, Any]:
    ensure_directories()
    if not file.filename:
        raise HTTPException(status_code=400, detail="Không xác định được tên file tải lên.")
    safe_name = Path(file.filename).name
    ext = Path(safe_name).suffix.lower()
    if ext not in {".xlsx", ".csv"}:
        raise HTTPException(
            status_code=400,
            detail="Hệ thống hỗ trợ định dạng .xlsx (Excel) hoặc .csv. Nếu file của bạn là .xls cũ, vui lòng lưu thành .xlsx.",
        )

    if replace_existing:
        for old_f in list(EXCEL_DIR.glob("*.xlsx")) + list(EXCEL_DIR.glob("*.csv")):
            if old_f.name != safe_name:
                old_f.unlink(missing_ok=True)

    target = EXCEL_DIR / safe_name
    content = await file.read()
    target.write_bytes(content)
    shared_saved = False
    try:
        lan_shared_dir = Path(r"\\172.18.100.60\working ddcvt\04-KHO\KhoAI\DATA_BO_SUNG")
        if lan_shared_dir.parent.exists():
            lan_shared_dir.mkdir(parents=True, exist_ok=True)
            (lan_shared_dir / safe_name).write_bytes(content)
            shared_saved = True
    except Exception:
        pass

    reload_result = data_engine.reload_all_files()
    shared_note = " & đã đưa lên thư mục chung LAN (DATA_BO_SUNG) cho cả phòng!" if shared_saved else ""
    return {
        "message": f"Đã nạp thành công file '{safe_name}' vào hệ thống kho{shared_note}",
        "filename": safe_name,
        "shared_to_lan": shared_saved,
        "reload": reload_result,
    }


@app.get("/api/data/download/{filename}")
def download_excel_file(filename: str):
    safe_name = Path(filename).name
    target = EXCEL_DIR / safe_name
    if not target.exists():
        target = GSHEETS_DIR / safe_name
    if not target.exists():
        raise HTTPException(status_code=404, detail=f"Không tìm thấy file '{safe_name}'.")
    return FileResponse(
        path=str(target),
        filename=safe_name,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.delete("/api/data/files/{filename}")
def delete_excel_file(filename: str) -> dict[str, Any]:
    safe_name = Path(filename).name
    target = EXCEL_DIR / safe_name
    if not target.exists():
        raise HTTPException(status_code=404, detail=f"Không tìm thấy file '{safe_name}'.")
    target.unlink()
    reload_result = data_engine.reload_all_files()
    return {
        "message": f"Đã xóa file '{safe_name}' và cập nhật lại dữ liệu kho.",
        "reload": reload_result,
    }


@app.post("/api/data/reload")
async def manual_reload_data() -> dict[str, Any]:
    data_res = data_engine.reload_all_files()
    gs_res = await data_engine.sync_all_google_sheets(force_reload=False)
    lan_res = await asyncio.to_thread(data_engine.sync_lan_folders, True)
    sop_res = sop_engine.reload()
    return {
        "message": "Đã làm mới toàn bộ 5+ Google Sheets, Excel cục bộ, Thư mục mạng LAN và tài liệu quy trình SOP.",
        "data": data_res,
        "google_sheets": gs_res,
        "lan": lan_res,
        "sops": sop_res,
    }


@app.get("/api/data/lan-folders")
def list_lan_folders_endpoint() -> dict[str, Any]:
    return {
        "folders": data_engine.get_lan_folders_config(),
        "available_files": data_engine.list_all_available_lan_files(),
    }


@app.post("/api/data/lan-folders")
def add_lan_folder_endpoint(req: LanFolderAddRequest) -> dict[str, Any]:
    try:
        added = data_engine.add_lan_folder(req.path, label=req.label, recent_only=req.recent_only)
        sync_res = data_engine.sync_lan_folders(force=True)
        return {
            "message": f"Đã kết nối và đồng bộ thư mục mạng LAN: {added['path']}",
            "folder": added,
            "sync": sync_res,
        }
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@app.post("/api/data/lan-folders/remove")
def remove_lan_folder_endpoint(req: LanFolderRemoveRequest) -> dict[str, Any]:
    remaining = data_engine.remove_lan_folder(req.path)
    sync_res = data_engine.sync_lan_folders(force=True)
    return {
        "message": "Đã gỡ thư mục mạng LAN khỏi danh sách đồng bộ.",
        "folders": remaining,
        "sync": sync_res,
    }


@app.post("/api/data/lan-sync")
def sync_lan_now_endpoint() -> dict[str, Any]:
    sync_res = data_engine.sync_lan_folders(force=True)
    return {
        "message": f"Đã đồng bộ {sync_res.get('synced_files', 0)} file ({sync_res.get('tables_count', 0)} bảng dữ liệu) từ mạng LAN!",
        **sync_res,
    }


@app.post("/api/data/reset-sample")
def reset_sample_data() -> dict[str, Any]:
    generate_sample_excel(force=True)
    generate_sample_sops(force=True)
    data_res = data_engine.reload_all_files()
    sop_res = sop_engine.reload()
    return {
        "message": "Đã khôi phục bộ dữ liệu Excel và quy trình kho mẫu.",
        "data": data_res,
        "sops": sop_res,
    }


@app.get("/api/data/google-sheets")
def list_google_sheets_endpoint() -> dict[str, Any]:
    return {
        "google_sheets": data_engine.get_google_sheets_config(),
        "auto_sync_minutes": get_settings()["auto_sync_minutes"],
    }


@app.post("/api/data/sync-all-google-sheets")
async def sync_all_google_sheets_endpoint() -> dict[str, Any]:
    res = await data_engine.sync_all_google_sheets(force_reload=False)
    return {
        "message": f"Đã đồng bộ {res.get('total_configured', 0)} Google Sheets kho ({res.get('updated_files', 0)} file có thay đổi mới)!",
        **res,
    }


@app.post("/api/data/google-sheets/remove")
def remove_google_sheet_endpoint(req: GoogleSheetRemoveRequest) -> dict[str, Any]:
    remaining = data_engine.remove_google_sheet(req.sheet_id)
    return {
        "message": "Đã gỡ Google Sheets khỏi danh sách đồng bộ.",
        "google_sheets": remaining,
    }


@app.post("/api/data/sync-google-sheet")
async def sync_google_sheet_endpoint(req: GoogleSheetSyncRequest) -> dict[str, Any]:
    try:
        before_tables = {t["table_name"] for t in data_engine.get_catalog()}
        res = await data_engine.sync_from_google_sheet(req.sheet_url, label=req.label)
        asyncio.create_task(
            asyncio.to_thread(
                data_engine.push_source_to_registry,
                str(res.get("sheet_id") or ""),
                res.get("label") or req.label or "Google Sheet mới",
                req.sheet_url,
            )
        )
        update_settings(
            google_sheet_url=req.sheet_url,
            auto_sync_minutes=req.auto_sync_minutes,
        )
        after_tables = [t["table_name"] for t in data_engine.get_catalog()]
        new_tables = [tn for tn in after_tables if tn not in before_tables]
        if not new_tables and res.get("prefix"):
            new_tables = [tn for tn in after_tables if tn.startswith(res["prefix"])]
        if new_tables:
            asyncio.create_task(
                asyncio.to_thread(
                    ai_agent.analyze_and_learn_tables,
                    res.get("label") or req.label or "Google Sheet mới",
                    new_tables,
                    "",
                )
            )
        return {
            "message": f"Đã liên kết & đồng bộ Google Sheets '{res.get('label', '')}' thành công! AI đang tự học cấu trúc bảng mới.",
            **res,
        }
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    except RuntimeError as exc:
        raise HTTPException(status_code=422, detail=str(exc)) from exc
    except Exception as exc:
        raise HTTPException(
            status_code=500,
            detail=f"Lỗi kết nối Google Sheets: {exc}",
        ) from exc


# -------------------- SOP ENDPOINTS --------------------


@app.get("/api/sops")
def list_sops() -> dict[str, Any]:
    return {"documents": sop_engine.list_documents()}


@app.get("/api/sops/{filename}")
def get_sop_detail(filename: str) -> dict[str, Any]:
    try:
        return sop_engine.get_document_content(filename)
    except FileNotFoundError as exc:
        raise HTTPException(status_code=404, detail=str(exc)) from exc


@app.post("/api/sops")
def create_or_update_sop(req: SopCreateRequest) -> dict[str, Any]:
    if not req.title.strip() or not req.content.strip():
        raise HTTPException(status_code=400, detail="Tiêu đề và nội dung quy trình không được để trống.")
    saved = sop_engine.save_markdown_sop(
        title=req.title,
        content=req.content,
        filename=req.filename,
    )
    return {"message": "Đã lưu tài liệu quy trình SOP.", **saved}


@app.post("/api/sops/upload")
async def upload_sop_file(file: UploadFile = File(...)) -> dict[str, Any]:
    ensure_directories()
    if not file.filename:
        raise HTTPException(status_code=400, detail="Không xác định được tên file.")
    safe_name = Path(file.filename).name
    ext = Path(safe_name).suffix.lower()
    if ext not in SUPPORTED_DOC_EXTS:
        raise HTTPException(
            status_code=400,
            detail="Tài liệu hỗ trợ: PDF (.pdf kể cả bản scan), Word (.docx), PowerPoint (.pptx), Markdown (.md), Văn bản (.txt) và Ảnh (.png, .jpg, .webp).",
        )
    content = await file.read()
    target = SOP_DIR / safe_name
    target.write_bytes(content)
    try:
        lan_shared_dir = Path(r"\\172.18.100.60\working ddcvt\04-KHO\KhoAI\DATA_BO_SUNG")
        if lan_shared_dir.parent.exists():
            lan_shared_dir.mkdir(parents=True, exist_ok=True)
            (lan_shared_dir / safe_name).write_bytes(content)
    except Exception:
        pass
    reload_res = await asyncio.to_thread(sop_engine.reload)
    return {
        "message": f"Đã đọc & nạp tài liệu '{safe_name}' (đã chia sẻ lên thư mục chung LAN).",
        "filename": safe_name,
        "sops": reload_res,
    }


@app.delete("/api/sops/{filename}")
def delete_sop_file(filename: str) -> dict[str, Any]:
    safe_name = Path(filename).name
    target = SOP_DIR / safe_name
    if not target.exists():
        raise HTTPException(status_code=404, detail=f"Không tìm thấy tài liệu '{safe_name}'.")
    target.unlink()
    reload_res = sop_engine.reload()
    return {"message": f"Đã xóa tài liệu '{safe_name}'.", "sops": reload_res}


# -------------------- SETTINGS & SAP ENDPOINTS --------------------


@app.get("/api/sap/config")
def get_sap_config_endpoint() -> dict[str, Any]:
    cfg = load_sap_config(include_decrypted_password=False)
    return {
        **cfg,
        "allowed_tcodes": sap_connector.get_allowed_tcodes(),
    }


@app.post("/api/sap/config")
def update_sap_config_endpoint(req: SapConfigUpdateRequest) -> dict[str, Any]:
    saved = save_sap_config(req.model_dump(exclude_none=True))
    return {
        "message": "Đã lưu cấu hình kết nối & tự động đăng nhập SAP an toàn (mật khẩu mã hóa DPAPI).",
        **saved,
        "allowed_tcodes": sap_connector.get_allowed_tcodes(),
    }


@app.post("/api/sap/test")
def test_sap_connection_endpoint() -> dict[str, Any]:
    try:
        info = sap_connector.test_connection()
        return {
            "message": f"Kết nối SAP thành công! Hệ thống: {info['system_name']} (Client {info['client']}) — User: {info['user']}",
            **info,
        }
    except Exception as exc:
        raise HTTPException(status_code=422, detail=str(exc)) from exc


@app.post("/api/sap/inspect")
def inspect_sap_screen_endpoint(req: SapInspectRequest) -> dict[str, Any]:
    try:
        return sap_connector.inspect_tcode_screen(req.tcode)
    except PermissionError as exc:
        raise HTTPException(status_code=403, detail=str(exc)) from exc
    except Exception as exc:
        raise HTTPException(status_code=422, detail=str(exc)) from exc


@app.post("/api/sap/query")
def run_sap_query_endpoint(req: SapQueryRequest) -> dict[str, Any]:
    try:
        res = sap_connector.run_report(
            tcode=req.tcode,
            params={
                "material": req.material,
                "plant": req.plant,
                "storage_location": req.storage_location,
                "date_from": req.date_from,
                "date_to": req.date_to,
                "movement_type": req.movement_type,
            },
            max_rows=req.max_rows,
        )
        cols = res.get("columns") or []
        rows = res.get("rows") or []
        if cols and rows:
            res["cached_sqlite_table"] = data_engine.save_sap_result_table(res["tcode"], cols, rows)
        return res
    except PermissionError as exc:
        raise HTTPException(status_code=403, detail=str(exc)) from exc
    except Exception as exc:
        raise HTTPException(status_code=422, detail=str(exc)) from exc


@app.get("/api/settings")
def get_settings_endpoint() -> dict[str, Any]:
    s = get_settings()
    return {
        "has_api_key": s["has_api_key"],
        "masked_api_key": s["masked_api_key"],
        "model": s["model"],
        "supported_models": s["supported_models"],
        "google_sheet_url": s["google_sheet_url"],
        "auto_sync_minutes": s["auto_sync_minutes"],
    }


@app.post("/api/settings")
def update_settings_endpoint(req: SettingsUpdateRequest) -> dict[str, Any]:
    s = update_settings(
        api_key=req.api_key,
        model=req.model,
        google_sheet_url=req.google_sheet_url,
        auto_sync_minutes=req.auto_sync_minutes,
    )
    return {
        "message": "Đã lưu cấu hình hệ thống.",
        "has_api_key": s["has_api_key"],
        "masked_api_key": s["masked_api_key"],
        "model": s["model"],
        "google_sheet_url": s["google_sheet_url"],
        "auto_sync_minutes": s["auto_sync_minutes"],
    }


@app.post("/api/ui/open-full")
def open_full_ui_window(request: Request):
    """Mở cửa sổ KhoAI toàn màn hình (Edge/Chrome --app) từ nút Mở rộng trên KhoAI Mini."""
    try:
        from app.desktop_bubble import hide_mini_window, open_app_window

        base = str(request.base_url).rstrip("/") + "/"
        hide_mini_window()
        open_app_window(base)
        return {"ok": True, "url": base}
    except Exception as exc:
        return {"ok": False, "error": str(exc)}


@app.post("/api/hr/daily-report/ingest")
async def ingest_daily_phu_kho_report_endpoint(request: Request):
    """Nhận báo cáo sáng Phụ kho tự động từ MacroDroid (Zalo KHO DD SHIPYARD — Phạm Tài) hoặc nhập tay."""
    ctype = (request.headers.get("content-type") or "").lower()
    payload: dict[str, Any] = {}
    if "application/json" in ctype:
        try:
            raw_json = await request.json()
            if isinstance(raw_json, dict):
                payload = raw_json
        except Exception:
            payload = {}
    else:
        try:
            form = await request.form()
            payload = {k: str(v) for k, v in form.items()}
        except Exception:
            raw_body = (await request.body()).decode("utf-8", errors="ignore").strip()
            if raw_body.startswith("{"):
                try:
                    payload = json.loads(raw_body)
                except Exception:
                    payload = {"text": raw_body}
            else:
                payload = {"text": raw_body}

    # Xác thực PIN/token nhẹ cho MacroDroid khi server có đặt KHOAI_ACCESS_PIN
    pin = _get_access_pin()
    if pin and not _is_local_request(request):
        provided = (
            str(payload.get("token") or "").strip()
            or (request.headers.get("x-khoai-pin") or "").strip()
            or (request.cookies.get("khoai_pin") or "").strip()
        )
        if provided != pin:
            raise HTTPException(status_code=401, detail="Thiếu hoặc sai mã token/PIN Phòng Kho.")

    text = str(payload.get("text") or payload.get("message") or payload.get("body") or "").strip()
    title = str(payload.get("title") or "").strip()
    sender = str(payload.get("sender") or "").strip()
    default_date = str(payload.get("date") or "").strip() or None

    if not text:
        raise HTTPException(status_code=400, detail="Thiếu nội dung báo cáo (text).")

    # Nếu gọi từ MacroDroid có truyền title/sender -> lọc đúng nhóm KHO DD SHIPYARD hoặc Phạm Tài
    if title or sender:
        meta_norm = strip_accents(f"{title} {sender} {text[:80]}")
        is_target_group = any(
            k in meta_norm
            for k in ("kho dd shipyard", "pham tai", "pham quoc tai")
        )
        if not is_target_group:
            return {"ok": False, "ignored": True, "reason": "Không phải tin nhắn từ nhóm KHO DD SHIPYARD / Phạm Tài."}
    else:
        if not looks_like_phu_kho_report(text):
            return {"ok": False, "ignored": True, "reason": "Nội dung không khớp mẫu báo cáo sáng Phụ kho."}

    nguon = f"Zalo {title}" if title else "Zalo KHO DD SHIPYARD"
    nguoi_bc = sender or "Phạm Quốc Tài"
    res = await asyncio.to_thread(
        ingest_phu_kho_report,
        data_engine,
        text,
        default_date,
        nguoi_bc,
        nguon,
        True,
    )
    return res


@app.get("/api/hr/daily-report")
def get_daily_phu_kho_report_endpoint(date: str = Query(default="")):
    """Trả về báo cáo sáng Phụ kho mới nhất hoặc theo ngày ?date=YYYY-MM-DD (kèm đối chiếu vân tay)."""
    conn = data_engine._connect(readonly=True)
    try:
        has_view = conn.execute(
            "SELECT 1 FROM sqlite_master WHERE type='view' AND name='v_bao_cao_phu_kho'"
        ).fetchone()
        if not has_view:
            return {"ok": True, "date": date, "total_records": 0, "so_nghi": 0, "so_di_lam": 0, "records": []}

        target_date = date.strip()[:10]
        if not target_date:
            row_max = conn.execute("SELECT MAX(ngay) FROM v_bao_cao_phu_kho").fetchone()
            target_date = str(row_max[0] or "") if row_max else ""
        if not target_date:
            return {"ok": True, "date": "", "total_records": 0, "so_nghi": 0, "so_di_lam": 0, "records": []}

        rows = [
            {k: v for k, v in dict(r).items() if k != "_search_norm"}
            for r in conn.execute(
                "SELECT * FROM v_bao_cao_phu_kho WHERE ngay = ? ORDER BY trang_thai DESC, ho_ten ASC",
                (target_date,),
            ).fetchall()
        ]
        so_nghi = sum(1 for r in rows if r.get("trang_thai") == "Nghỉ")
        so_di_lam = sum(1 for r in rows if r.get("trang_thai") == "Đi làm")
        return {
            "ok": True,
            "date": target_date,
            "total_records": len(rows),
            "so_nghi": so_nghi,
            "so_di_lam": so_di_lam,
            "records": rows,
        }
    finally:
        conn.close()


# -------------------- STATIC FRONTEND --------------------

STATIC_DIR.mkdir(parents=True, exist_ok=True)
app.mount("/static", StaticFiles(directory=str(STATIC_DIR)), name="static")


@app.middleware("http")
async def _no_cache_ui_assets(request: Request, call_next):
    response = await call_next(request)
    p = request.url.path
    if p == "/" or p.endswith((".html", ".js", ".css")):
        response.headers["Cache-Control"] = "no-store, no-cache, must-revalidate, max-age=0"
        response.headers["Pragma"] = "no-cache"
    return response


@app.get("/")
def serve_index():
    index_file = STATIC_DIR / "index.html"
    if not index_file.exists():
        return {"message": "Warehouse AI Chatbot API is running."}
    return FileResponse(
        str(index_file),
        headers={"Cache-Control": "no-store, no-cache, must-revalidate, max-age=0"},
    )
