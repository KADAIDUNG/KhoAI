@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"

echo ====================================================================
echo   DONG GOI & PHAT HANH BAN CAP NHAT KHOAI LEN GITHUB + LAN
echo ====================================================================

set /p NOTES="Nhap ghi chu ban cap nhat (VD: Sua giao dien, them sheet moi): "
if "%NOTES%"=="" set "NOTES=Cap nhat tinh nang va toi uu he thong."

for /f "usebackq delims=" %%V in (`".venv\Scripts\python.exe" -c "from app.config import APP_VERSION; print(APP_VERSION)"`) do set "VER=%%V"
echo Phien ban hien tai trong app\config.py: v%VER%
echo.

echo [1/4] Dang dong goi KhoAI.exe...
".venv\Scripts\python.exe" -m PyInstaller --noconfirm --clean --onedir --windowed --name KhoAI --icon assets\khoai.ico --collect-submodules uvicorn --collect-submodules google.genai --collect-submodules pystray --hidden-import win32gui --hidden-import win32con --hidden-import win32com.client --hidden-import PIL._tkinter_finder --hidden-import docx run_desktop.pyw
if errorlevel 1 (
    echo LOI khi build PyInstaller!
    pause
    exit /b 1
)

echo [2/4] Dang nen releases\KhoAI_Portable.zip (khong kem .env bi mat)...
powershell -NoProfile -ExecutionPolicy Bypass -Command ^
  "$src = '%CD%'; $dst = '$src\dist\KhoAI'; " ^
  "New-Item -ItemType Directory -Force \"$dst\static\",\"$dst\assets\",\"$dst\data\gsheets\",\"$dst\data\excel\",\"$dst\data\sop\",\"$src\releases\" | Out-Null; " ^
  "Copy-Item \"$src\static\index.html\",\"$src\static\styles.css\",\"$src\static\app.js\",\"$src\static\mascot_logo.png\" \"$dst\static\\\" -Force; " ^
  "Copy-Item \"$src\assets\khoai.ico\" \"$dst\assets\\\" -Force; " ^
  "Copy-Item \"$src\.env.example\" \"$dst\.env.example\" -Force -ErrorAction SilentlyContinue; " ^
  "Copy-Item \"$src\data\google_sheets.json\" \"$dst\data\\\" -Force; " ^
  "Set-Content \"$dst\Cai_Shortcut_Va_Tu_Khoi_Dong.bat\" \"@echo off`r`ncd /d `\"%%~dp0`\"`r`nstart `\"`\" `\"%%~dp0KhoAI.exe`\" --install\" -Encoding ASCII; " ^
  "$zip = \"$src\releases\KhoAI_Portable.zip\"; Remove-Item $zip -Force -ErrorAction SilentlyContinue; " ^
  "$ProgressPreference = 'SilentlyContinue'; Compress-Archive -Path $dst -DestinationPath $zip -CompressionLevel Optimal"

".venv\Scripts\python.exe" -c "import json, pathlib; pathlib.Path('releases/version.json').write_text(json.dumps({'version': r'%VER%', 'zip': 'KhoAI_Portable.zip', 'notes': r'%NOTES%'}, ensure_ascii=False, indent=2), encoding='utf-8')"

echo [3/4] Dang day len GitHub (KADAIDUNG/KhoAI)...
git add -A
git commit -m "Release v%VER%: %NOTES%"
git push origin main

echo [4/4] Dang dong bo ban du phong len o mang chung LAN (neu co)...
set "REL_DIR=\\172.18.100.60\working ddcvt\04-KHO\KhoAI\releases"
if exist "\\172.18.100.60\working ddcvt\04-KHO" (
    if not exist "%REL_DIR%" mkdir "%REL_DIR%"
    copy /Y "releases\KhoAI_Portable.zip" "%REL_DIR%\KhoAI_Portable.zip" >nul
    copy /Y "releases\version.json" "%REL_DIR%\version.json" >nul
)

echo.
echo HOAN TAT! Da phat hanh KhoAI v%VER% len GitHub!
echo Moi may da cai KhoAI.exe se tu dong nhan thong bao cap nhat!
pause
