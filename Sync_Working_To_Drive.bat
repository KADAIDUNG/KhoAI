@echo off
chcp 65001 >nul
setlocal
echo === KHOAI: DONG BO GUONG 1 CHIEU (Z:\04-KHO -^> Google Drive KhoAI) ===
echo Thu muc dich: https://drive.google.com/drive/folders/1_bCTYGesPqtE10zDbNAgW3E00-V-HS-s
echo.

set "SRC_ROOT=Z:\04-KHO"
if not exist "%SRC_ROOT%" set "SRC_ROOT=\\172.18.100.60\working ddcvt\04-KHO"

set "RCLONE=%~dp0tools\rclone.exe"
if exist "%RCLONE%" (
    echo [CHE DO PORTABLE - KHONG CAN ADMIN] Dung rclone.exe...
    "%RCLONE%" sync "%SRC_ROOT%\HỒ SƠ NHÂN SỰ PHÒNG KHO" "gdrive:HỒ SƠ NHÂN SỰ PHÒNG KHO" --drive-root-folder-id=1_bCTYGesPqtE10zDbNAgW3E00-V-HS-s --create-empty-src-dirs --exclude "~$*" --exclude "*.tmp" --exclude "Thumbs.db" -v
    "%RCLONE%" sync "%SRC_ROOT%\KhoAI\DATA_BO_SUNG" "gdrive:DATA_BO_SUNG" --drive-root-folder-id=1_bCTYGesPqtE10zDbNAgW3E00-V-HS-s --create-empty-src-dirs --exclude "~$*" --exclude "*.tmp" --exclude "Thumbs.db" -v
    "%RCLONE%" sync "%SRC_ROOT%\HỒ SƠ ISO" "gdrive:HỒ SƠ ISO" --drive-root-folder-id=1_bCTYGesPqtE10zDbNAgW3E00-V-HS-s --create-empty-src-dirs --exclude "~$*" --exclude "*.tmp" --exclude "Thumbs.db" -v
    "%RCLONE%" sync "%SRC_ROOT%\02-Report" "gdrive:02-Report" --drive-root-folder-id=1_bCTYGesPqtE10zDbNAgW3E00-V-HS-s --create-empty-src-dirs --exclude "~$*" --exclude "*.tmp" --exclude "Thumbs.db" -v
    "%RCLONE%" sync "%SRC_ROOT%\CHỨNG TỪ NX DDCVT" "gdrive:CHỨNG TỪ NX DDCVT" --drive-root-folder-id=1_bCTYGesPqtE10zDbNAgW3E00-V-HS-s --create-empty-src-dirs --exclude "~$*" --exclude "*.tmp" --exclude "Thumbs.db" -v
    echo.
    echo [HOAN TAT] Da dong bo guong 1 chieu Z:\04-KHO -^> Google Drive KhoAI!
    exit /b 0
)

echo [CHUA TIM THAY tools\rclone.exe]
pause
exit /b 1
endlocal
