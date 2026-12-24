@echo off
chcp 65001 >nul
set PYTHONIOENCODING=utf-8
cd /d "%~dp0"

echo =======================================================
echo   ETERNAL RETURN TOOL - CAI DAT ^& KIEM TRA MOI TRUONG
echo =======================================================
echo.

where python >nul 2>&1
if %errorlevel% neq 0 (
    echo [i] May chua cai Python. Dang thu cai Python 3.12 ^(co san tkinter^)...
    where winget >nul 2>&1
    if %errorlevel% equ 0 (
        winget install -e --id Python.Python.3.12 --scope user --accept-package-agreements --accept-source-agreements
    ) else (
        echo [!] Dang tai bo cai Python 3.12 chinh thuc tu python.org...
        powershell -NoProfile -Command "Invoke-WebRequest -Uri 'https://www.python.org/ftp/python/3.12.8/python-3.12.8-amd64.exe' -OutFile '$env:TEMP\python-3.12.8-amd64.exe'"
        if not exist "%TEMP%\python-3.12.8-amd64.exe" (
            echo [-] Khong tai duoc Python. Vui long cai thu cong tai https://www.python.org/downloads/ ^(tick "Add Python to PATH"^).
            pause
            exit /b 1
        )
        "%TEMP%\python-3.12.8-amd64.exe" /quiet InstallAllUsers=0 PrependPath=1 Include_pip=1 Include_tcltk=1
        del "%TEMP%\python-3.12.8-amd64.exe" >nul 2>&1
    )
    echo.
    echo [!] Da cai xong Python. Hay DONG cua so nay va chay lai Cai_Dat_Va_Kiem_Tra.bat de nhan PATH moi.
    pause
    exit /b 0
)

echo [+] Da tim thay Python:
python --version
echo.

echo [i] Dang kiem tra / cai dat thu vien openpyxl va requests...
python -m pip install --upgrade openpyxl requests
if %errorlevel% neq 0 (
    echo [-] Loi khi cai dat thu vien. Kiem tra ket noi mang va thu lai.
    pause
    exit /b 1
)

echo.
echo [i] Dang kiem tra tkinter, openpyxl, requests...
python -c "import tkinter, openpyxl, requests; print('[OK] Tat ca thanh phan san sang! Tkinter', tkinter.TkVersion)"
if %errorlevel% neq 0 (
    echo [-] Thieu tkinter hoac thu vien. Vui long cai lai Python va giu tuy chon tcl/tk.
    pause
    exit /b 1
)

echo.
echo [i] Dang kiem tra file GameResult_.csv tren may...
python -c "import sys; sys.path.insert(0, 'system'); import er_extract as er; p = er.find_game_csv(); print('[OK] Tim thay:' , p) if p else print('[!] Chua thay GameResult_.csv (van co the chon thu cong trong app).')"

echo.
echo [OK] Hoan tat! Ban co the nhap dup start.bat de mo ung dung.
pause
