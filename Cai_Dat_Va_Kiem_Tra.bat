@echo off
setlocal EnableDelayedExpansion
chcp 65001 >nul
set PYTHONIOENCODING=utf-8
cd /d "%~dp0"

echo =======================================================
echo   ETERNAL RETURN TOOL - CAI DAT ^& KIEM TRA MOI TRUONG
echo =======================================================
echo.

call :find_python
if defined PY_CMD goto found_python

echo [i] May chua cai Python that ^(hoac chi co shortcut gia cua Microsoft Store^).
echo [i] Dang cai Python 3.12 ^(co san tkinter^)...
echo.

where winget >nul 2>&1
if !errorlevel! equ 0 (
    winget install -e --id Python.Python.3.12 --scope user --accept-package-agreements --accept-source-agreements
    call :find_python
    if defined PY_CMD goto found_python
)

echo [i] Dang tai bo cai Python 3.12 chinh thuc tu python.org...
powershell -NoProfile -Command "Invoke-WebRequest -Uri 'https://www.python.org/ftp/python/3.12.8/python-3.12.8-amd64.exe' -OutFile '$env:TEMP\python-3.12.8-amd64.exe'"
if not exist "%TEMP%\python-3.12.8-amd64.exe" (
    echo [-] Khong tai duoc Python. Vui long cai thu cong tai https://www.python.org/downloads/
    echo     ^(Nho tick "Add Python to PATH" khi cai^).
    pause
    exit /b 1
)
echo [i] Dang cai dat Python 3.12... vui long cho 1-2 phut...
"%TEMP%\python-3.12.8-amd64.exe" /quiet InstallAllUsers=0 PrependPath=1 Include_pip=1 Include_tcltk=1
del "%TEMP%\python-3.12.8-amd64.exe" >nul 2>&1

call :find_python
if not defined PY_CMD (
    echo.
    echo [!] Da cai xong Python. Hay DONG cua so nay va chay lai Cai_Dat_Va_Kiem_Tra.bat.
    pause
    exit /b 0
)

:found_python
echo [+] Da tim thay Python that: !PY_CMD!
!PY_CMD! --version
echo.

echo [i] Dang kiem tra / cai dat thu vien openpyxl va requests...
!PY_CMD! -m pip install --upgrade openpyxl requests
if !errorlevel! neq 0 (
    echo [-] Loi khi cai dat thu vien. Kiem tra ket noi mang va thu lai.
    pause
    exit /b 1
)

echo.
echo [i] Dang kiem tra tkinter, openpyxl, requests...
!PY_CMD! -c "import tkinter, openpyxl, requests; print('[OK] Tat ca thanh phan san sang! Tkinter', tkinter.TkVersion)"
if !errorlevel! neq 0 (
    echo [-] Thieu tkinter hoac thu vien. Vui long cai lai Python va giu tuy chon tcl/tk.
    pause
    exit /b 1
)

echo.
echo [i] Dang kiem tra file GameResult_.csv tren may...
!PY_CMD! -c "import sys; sys.path.insert(0, 'system'); import er_extract as er; p = er.find_game_csv(); print('[OK] Tim thay:', p) if p else print('[!] Chua thay GameResult_.csv (van co the chon thu cong trong app).')"

echo.
echo [OK] Hoan tat! Ban co the nhap dup start.bat de mo ung dung.
pause
exit /b 0

:find_python
set "PY_CMD="
python -c "import sys" >nul 2>&1
if !errorlevel! equ 0 (
    set "PY_CMD=python"
    exit /b 0
)
py -3 -c "import sys" >nul 2>&1
if !errorlevel! equ 0 (
    set "PY_CMD=py -3"
    exit /b 0
)
for /d %%D in ("%LOCALAPPDATA%\Programs\Python\Python3*" "C:\Program Files\Python3*") do (
    if exist "%%~fD\python.exe" (
        "%%~fD\python.exe" -c "import sys" >nul 2>&1
        if !errorlevel! equ 0 (
            set PY_CMD="%%~fD\python.exe"
            exit /b 0
        )
    )
)
exit /b 1
