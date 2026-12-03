@echo off
chcp 65001 >nul
cd /d "%~dp0"

echo ============================================
echo   BUILD WINDOWS EXE - VOLVO INVOICE TOOL
echo ============================================
echo.

if not exist "venv\Scripts\python.exe" (
    echo [LOI] Chua cai dat moi truong (khong tim thay venv).
    echo Vui long chay install.bat truoc!
    echo.
    pause
    exit /b 1
)

echo [1/2] Dang cai dat PyInstaller...
"venv\Scripts\python.exe" -m pip install pyinstaller
if errorlevel 1 (
    echo.
    echo [LOI] Khong the cai dat PyInstaller.
    pause
    exit /b 1
)

echo.
echo [2/2] Dang dong goi VolvoInvoiceTool.exe...
"venv\Scripts\python.exe" -m PyInstaller ^
    --noconfirm ^
    --clean ^
    --onefile ^
    --windowed ^
    --name VolvoInvoiceTool ^
    --add-data "templates;templates" ^
    --add-data "data\template\template.xlsx;data\template" ^
    --collect-submodules pdfplumber ^
    --collect-submodules openpyxl ^
    desktop.py

if errorlevel 1 (
    echo.
    echo [LOI] Build that bai!
    pause
    exit /b 1
)

echo.
echo ============================================
echo   BUILD THANH CONG!
echo   File chay: dist\VolvoInvoiceTool.exe
echo ============================================
echo.
pause
