@echo off
chcp 65001 >nul
setlocal
set "RCLONE=%~dp0tools\rclone.exe"
if not exist "%RCLONE%" (
    echo [LOI] Khong tim thay %RCLONE%
    pause
    exit /b 1
)
echo === KET NOI GOOGLE DRIVE CHO KHOAI (KHONG CAN QUYEN ADMIN) ===
echo Trinh duyet se mo trang dang nhap Google (chon tai khoan doanhkiet1233@gmail.com va bam Allow).
echo.
"%RCLONE%" config create gdrive drive scope drive root_folder_id 1_bCTYGesPqtE10zDbNAgW3E00-V-HS-s
echo.
echo [XONG] Da ket noi thanh cong! Dang chay dong bo thu lan dau (Z:\04-KHO -^> Google Drive KhoAI)...
call "%~dp0Sync_Working_To_Drive.bat"
pause
endlocal
