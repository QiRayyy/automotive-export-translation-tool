@echo off
chcp 65001 >nul
cd /d %~dp0

echo ============================================================
echo  汽车出口业务专用翻译工具 - 精简版 exe 打包脚本
echo  （不含图片 OCR / 扫描 PDF OCR，其余功能完整）
echo ============================================================

echo.
echo [1/3] 安装 PyInstaller...
if exist venv\Scripts\pip.exe (
    venv\Scripts\pip install pyinstaller
) else (
    pip install pyinstaller
)

echo.
echo [2/3] PyInstaller 打包中（约需 5~15 分钟）...
if exist venv\Scripts\pyinstaller.exe (
    venv\Scripts\pyinstaller --noconfirm --clean --onedir --name "汽车翻译工具" --exclude-module easyocr --exclude-module torch --exclude-module torchvision --exclude-module numpy --exclude-module cv2 --add-data "terms.json;." --add-data "config.json;." app.py
) else (
    pyinstaller --noconfirm --clean --onedir --name "汽车翻译工具" --exclude-module easyocr --exclude-module torch --exclude-module torchvision --exclude-module numpy --exclude-module cv2 --add-data "terms.json;." --add-data "config.json;." app.py
)

echo.
echo [3/3] 压缩为 zip（方便微信发送）...
powershell -Command "Compress-Archive -Path 'dist\汽车翻译工具\*' -DestinationPath '汽车翻译工具_精简版.zip' -Force"

echo.
echo ============================================================
echo  打包完成！发送文件：
echo  %~dp0汽车翻译工具_精简版.zip
echo  堂哥收到后：解压到任意目录，双击“汽车翻译工具.exe”
echo  程序会自动打开浏览器使用，无需安装 Python。
echo ============================================================
pause
