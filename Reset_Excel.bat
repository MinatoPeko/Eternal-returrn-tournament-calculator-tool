@echo off
chcp 65001 >nul
set PYTHONIOENCODING=utf-8
cd /d "%~dp0"

echo =======================================================
echo   ETERNAL RETURN - RESET FILE EXCEL VE TRANG THAI MOI
echo =======================================================
echo.
set "PY_CMD="
python -c "import sys" >nul 2>&1
if %errorlevel% equ 0 set "PY_CMD=python"
if not defined PY_CMD (
    py -3 -c "import sys" >nul 2>&1
    if %errorlevel% equ 0 set "PY_CMD=py -3"
)
if not defined PY_CMD (
    echo [!] May chua co Python that. Vui long chay Cai_Dat_Va_Kiem_Tra.bat truoc!
    pause
    exit /b 1
)
%PY_CMD% system\init_excel.py
echo.
if %errorlevel% equ 0 (
    echo [OK] File tournament_results.xlsx da duoc reset sach se!
) else (
    echo [!] Co loi xay ra khi reset. Hay dam bao ban da DONG file Excel truoc khi reset!
)
echo.
pause
