@echo off
chcp 65001 >nul
set PYTHONUTF8=1
cd /d "%~dp0"
where py >nul 2>nul
if %errorlevel%==0 (
    py doi_soat_vat.py %*
) else (
    python doi_soat_vat.py %*
)
echo.
pause
