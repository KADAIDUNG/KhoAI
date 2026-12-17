@echo off
chcp 65001 >nul
echo ====================================================================
echo   CAI DAT KHO-AI ASSISTANT (TU CHAY KHI MO MAY + BONG BONG CHAT)
echo ====================================================================
cd /d "%~dp0"

if not exist ".venv\Scripts\python.exe" (
    echo Dang khoi tao moi truong Python...
    uv sync
)

".venv\Scripts\python.exe" install_desktop_app.py --install --launch

echo.
echo ====================================================================
echo   HOAN TAT! Bong bong chat KhoAI da hien o goc duoi ben phai man hinh.
echo   - Tu dong chay moi khi khoi dong Windows.
echo   - Phim tat mo nhanh khung chat tu moi phan mem: Ctrl + Shift + K
echo   - Chuot phai vao bong bong de xem menu tuy chon.
echo ====================================================================
pause
