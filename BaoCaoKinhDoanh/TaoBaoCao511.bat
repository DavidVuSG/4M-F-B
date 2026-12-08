@echo off
REM ==================================================================
REM  Tao bao cao tong the doanh thu 511 theo nha hang
REM  Cach dung:
REM    - Bam dup vao file nay (dung file Reconcile cung thu muc), hoac
REM    - Keo-tha file Excel nguon vao file nay.
REM  Ket qua: BaoCao_TongThe_511.xlsx (tu mo sau khi tao xong)
REM ==================================================================
setlocal
chcp 65001 >nul
set PYTHONIOENCODING=utf-8
set PYTHONUTF8=1
cd /d "%~dp0"

REM --- Tim Python ---
set "PY="
where py >nul 2>nul && set "PY=py -3"
if not defined PY (
    where python >nul 2>nul && set "PY=python"
)
if not defined PY (
    echo.
    echo [LOI] Chua cai Python tren may.
    echo Tai Python tai https://www.python.org/downloads/
    echo Khi cai NHO tick o "Add python.exe to PATH", sau do chay lai file nay.
    echo.
    pause
    exit /b 1
)

REM --- Cai thu vien openpyxl neu chua co (chi lan dau) ---
%PY% -c "import openpyxl" >nul 2>nul
if errorlevel 1 (
    echo Dang cai thu vien openpyxl ^(chi lan dau^)...
    %PY% -m pip install --user --quiet openpyxl
    if errorlevel 1 (
        echo [LOI] Khong cai duoc openpyxl. Kiem tra ket noi mang roi chay lai.
        pause
        exit /b 1
    )
)

REM --- Chay script ---
echo.
if "%~1"=="" (
    %PY% "%~dp0tao_bao_cao_511.py"
) else (
    %PY% "%~dp0tao_bao_cao_511.py" "%~1" "%~dp0BaoCao_TongThe_511.xlsx"
)
if errorlevel 1 (
    echo.
    echo [LOI] Tao bao cao KHONG thanh cong. Xem thong bao o tren.
    pause
    exit /b 1
)

echo.
echo Xong! Dang mo bao cao...
start "" "%~dp0BaoCao_TongThe_511.xlsx"
timeout /t 5 >nul
endlocal
