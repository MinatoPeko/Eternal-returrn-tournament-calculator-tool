@echo off
setlocal EnableDelayedExpansion
chcp 65001 >nul
set PYTHONIOENCODING=utf-8
cd /d "%~dp0"

if exist "system\python\pythonw.exe" (
    start "" "system\python\pythonw.exe" system\app_gui.py
    exit /b 0
)

python -c "import sys" >nul 2>&1
if !errorlevel! equ 0 (
    for /f "delims=" %%E in ('python -c "import sys,os; print(os.path.join(os.path.dirname(sys.executable),'pythonw.exe'))"') do (
        if exist "%%~fE" (
            start "" "%%~fE" system\app_gui.py
            exit /b 0
        )
    )
    python system\app_gui.py
    if !errorlevel! neq 0 pause
    exit /b 0
)

py -3 -c "import sys" >nul 2>&1
if !errorlevel! equ 0 (
    for /f "delims=" %%E in ('py -3 -c "import sys,os; print(os.path.join(os.path.dirname(sys.executable),'pythonw.exe'))"') do (
        if exist "%%~fE" (
            start "" "%%~fE" system\app_gui.py
            exit /b 0
        )
    )
    py -3 system\app_gui.py
    if !errorlevel! neq 0 pause
    exit /b 0
)

for /d %%D in ("%LOCALAPPDATA%\Programs\Python\Python3*" "C:\Program Files\Python3*") do (
    if exist "%%~fD\pythonw.exe" (
        start "" "%%~fD\pythonw.exe" system\app_gui.py
        exit /b 0
    )
)

echo [!] May chua co Python that. Vui long chay file Cai_Dat_Va_Kiem_Tra.bat truoc!
pause
exit /b 1
