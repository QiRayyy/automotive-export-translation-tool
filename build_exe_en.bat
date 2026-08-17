@echo off
setlocal
cd /d "%~dp0"

echo ============================================================
echo  Translation Tool - Lite EXE Build Script
echo  (No image OCR / scanned PDF OCR; other functions included)
echo ============================================================

echo.
echo [0/4] Cleaning old build output...
if exist build rmdir /s /q build
if exist dist rmdir /s /q dist

echo.
echo [1/4] Checking app.py version...
findstr /C:"v3" app.py >nul
if errorlevel 1 (
    echo ERROR: app.py does not contain v3 marker! Please check the file.
    pause
    exit /b 1
)
echo app.py version OK.

echo.
echo [2/4] Installing PyInstaller...
if exist venv\Scripts\python.exe (
    venv\Scripts\python.exe -m pip install pyinstaller
) else (
    python -m pip install pyinstaller
)

echo.
echo [3/4] Building with PyInstaller (5-15 minutes)...
if exist venv\Scripts\python.exe (
    venv\Scripts\python.exe -m PyInstaller --noconfirm --clean --onedir --name "TranslationTool" --exclude-module easyocr --exclude-module torch --exclude-module torchvision --exclude-module numpy --exclude-module cv2 --add-data "terms.json;." --add-data "config.json;." app.py
) else (
    python -m PyInstaller --noconfirm --clean --onedir --name "TranslationTool" --exclude-module easyocr --exclude-module torch --exclude-module torchvision --exclude-module numpy --exclude-module cv2 --add-data "terms.json;." --add-data "config.json;." app.py
)

echo.
echo [4/4] Zipping...
powershell -Command "Compress-Archive -Path 'dist\TranslationTool\*' -DestinationPath 'TranslationTool_lite.zip' -Force"

echo.
echo ============================================================
echo  DONE. Send this zip via WeChat:
echo  %~dp0TranslationTool_lite.zip
echo  Receiver: unzip, then double-click TranslationTool.exe
echo ============================================================
pause
