@echo off
chcp 65001 >nul
rem 重新打包 exe（需要：pip install pyinstaller pillow）
rem 产物：dist\ExamPaperExporter.exe
cd /d "%~dp0"

python -m PyInstaller --noconfirm --clean --onefile --windowed ^
  --name "ExamPaperExporter" ^
  --icon "%~dp0app.ico" ^
  --collect-all docx ^
  --collect-all openpyxl ^
  --collect-all browser_cookie3 ^
  --hidden-import lz4.block ^
  --hidden-import Crypto.Cipher.AES ^
  --hidden-import PIL._tkinter_finder ^
  --exclude-module PyQt5 --exclude-module PyQt6 --exclude-module PySide2 --exclude-module PySide6 ^
  --exclude-module matplotlib --exclude-module pandas --exclude-module scipy --exclude-module seaborn ^
  --exclude-module IPython --exclude-module jupyter --exclude-module notebook ^
  --distpath "%~dp0dist" ^
  --workpath "%~dp0build" ^
  --specpath "%~dp0" ^
  "%~dp0paper_exporter.pyw"

if errorlevel 1 (
  echo.
  echo [失败] 打包出错，请看上面的提示
) else (
  echo.
  echo [完成] 已生成 dist\ExamPaperExporter.exe
)
pause
