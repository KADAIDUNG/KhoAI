@echo off
chcp 65001 >nul
echo ====================================================================
echo   GO CAI DAT TU KHOI DONG KHO-AI ASSISTANT
echo ====================================================================
cd /d "%~dp0"

if exist ".venv\Scripts\python.exe" (
    ".venv\Scripts\python.exe" install_desktop_app.py --uninstall
)

powershell -NoProfile -Command "Get-CimInstance Win32_Process | Where-Object { $_.CommandLine -like '*run_desktop.pyw*' } | ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }"

echo.
echo Da tat ung dung bong bong va go khoi danh sach tu khoi dong Windows.
pause
