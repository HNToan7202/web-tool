@echo off
chcp 65001 >nul
cd /d "%~dp0"

echo ============================================
echo   KHOI DONG LOCAL HOST - VOLVO INVOICE TOOL
echo ============================================
echo.

if not exist "venv\Scripts\python.exe" (
    echo [LOI] Chua cai dat moi truong (khong tim thay venv).
    echo Vui long click chay file install.bat truoc!
    echo.
    pause
    exit /b 1
)

echo Dang mo trinh duyet tai http://127.0.0.1:5000 ...
echo Nhan Ctrl+C hoac dong cua so nay de tat server.
echo.

start /b cmd /c "timeout /t 2 /nobreak >nul && start http://127.0.0.1:5000"
"venv\Scripts\python.exe" app.py

if errorlevel 1 (
    echo.
    echo [LOI] Server da dung voi ma loi %errorlevel%.
    pause
)
