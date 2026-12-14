@echo off
setlocal enabledelayedexpansion
chcp 65001 >nul
set PYTHONUTF8=1
cd /d "%~dp0"
python tra_mst.py %*
if errorlevel 1 goto het
echo.
echo ===== Check hoa don voi MST vua tra =====
set HD=
for %%f in (%*) do if /i "%%~xf"==".xlsx" set HD=!HD! "%%~f"
python check_mst.py --mo !HD!
:het
echo.
pause
