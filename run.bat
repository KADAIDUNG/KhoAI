@echo off
chcp 65001 >nul
echo ========================================================
echo   KHO-AI ASSISTANT - TRO LY AI BO PHAN KHO (FASTAPI)
echo ========================================================
cd /d "%~dp0"

if exist ".venv\Scripts\python.exe" (
    echo Dang khoi dong Web App tai http://localhost:8000 ...
    ".venv\Scripts\python.exe" -m uvicorn app.main:app --host 0.0.0.0 --port 8000 --reload
) else (
    echo Chua tim thay moi truong .venv. Dang khoi tao bang uv...
    uv sync
    ".venv\Scripts\python.exe" -m uvicorn app.main:app --host 0.0.0.0 --port 8000 --reload
)
pause
