@echo off
chcp 65001 >nul
set PYTHONIOENCODING=utf-8
cd /d "%~dp0"

if exist "system\python\pythonw.exe" (
    start "" "system\python\pythonw.exe" system\app_gui.py
    exit /b 0
)

where pythonw >nul 2>&1
if %errorlevel% equ 0 (
    start "" pythonw system\app_gui.py
    exit /b 0
)

where python >nul 2>&1
if %errorlevel% equ 0 (
    python system\app_gui.py
    if %errorlevel% neq 0 pause
    exit /b 0
)

echo [!] May chua co Python. Vui long chay file Cai_Dat_Va_Kiem_Tra.bat truoc!
pause
exit /b 1
