@echo off
chcp 65001 >nul
cd /d "%~dp0"

echo ============================================
echo   CAI DAT THU VIEN - VOLVO INVOICE TOOL
echo ============================================
echo.

set "PYTHON_CMD="
where python >nul 2>&1
if %errorlevel%==0 (
    set "PYTHON_CMD=python"
) else (
    where py >nul 2>&1
    if %errorlevel%==0 (
        set "PYTHON_CMD=py"
    )
)

if "%PYTHON_CMD%"=="" (
    echo [LOI] Khong tim thay Python tren may!
    echo Vui long cai dat Python 3.10+ tu https://www.python.org/downloads/
    echo Luu y: Tich chon "Add Python to PATH" khi cai dat.
    echo.
    pause
    exit /b 1
)

echo [1/3] Dang kiem tra / tao moi truong ao (venv)...
if not exist "venv\Scripts\python.exe" (
    %PYTHON_CMD% -m venv venv
    if errorlevel 1 (
        echo.
        echo [LOI] Khong the tao virtual environment.
        pause
        exit /b 1
    )
) else (
    echo Da co san thu muc venv.
)

echo.
echo [2/3] Dang cap nhat pip...
"venv\Scripts\python.exe" -m pip install --upgrade pip

echo.
echo [3/3] Dang cai dat thu vien tu requirements.txt...
"venv\Scripts\python.exe" -m pip install -r requirements.txt
if errorlevel 1 (
    echo.
    echo [LOI] Cai dat thu vien that bai! Vui long kiem tra lai ket noi mang hoac Python.
    pause
    exit /b 1
)

echo.
echo ============================================
echo   CAI DAT HOAN TAT!
echo   Ban co the click vao file start.bat de chay.
echo ============================================
echo.
pause
