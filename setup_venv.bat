@echo off
setlocal
cd /d "%~dp0"

echo ============================================================
echo  Rebuild Python venv for Translation Tool
echo ============================================================
echo.
echo This script will DELETE the old venv folder and create a new one.
echo Make sure all cmd windows and TranslationTool.exe are closed.
echo.
pause

echo.
echo [1/3] Removing old venv...
if exist venv rmdir /s /q venv

echo.
echo [2/3] Creating new venv...
python -m venv venv
if errorlevel 1 (
    echo ERROR: python -m venv failed. Please install Python 3.8+ first.
    pause
    exit /b 1
)

echo.
echo [3/3] Installing dependencies...
venv\Scripts\python.exe -m pip install --upgrade pip
venv\Scripts\python.exe -m pip install flask requests python-docx openpyxl pdfplumber Pillow pypdfium2 pyinstaller

echo.
echo ============================================================
echo  DONE. Now run build_exe_en.bat to build the exe.
echo ============================================================
pause
