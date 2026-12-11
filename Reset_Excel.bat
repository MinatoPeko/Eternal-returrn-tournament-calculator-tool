@echo off
chcp 65001 >nul
set PYTHONIOENCODING=utf-8
cd /d "%~dp0"

echo =======================================================
echo   ETERNAL RETURN - RESET FILE EXCEL VE TRANG THAI MOI
echo =======================================================
echo.
python system\init_excel.py
echo.
if %errorlevel% equ 0 (
    echo [OK] File tournament_results.xlsx da duoc reset sach se!
) else (
    echo [!] Co loi xay ra khi reset. Hay dam bao ban da DONG file Excel truoc khi reset!
)
echo.
pause
