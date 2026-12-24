@echo off
setlocal enabledelayedexpansion
cd /d "%~dp0"
rem 优先用同目录已打包好的 exe（免装 Python）
if exist "%~dp0..\学习通试题导出器.exe" (
    start "" "%~dp0..\学习通试题导出器.exe"
    exit /b 0
)
if exist "%~dp0dist\ExamPaperExporter.exe" (
    start "" "%~dp0dist\ExamPaperExporter.exe"
    exit /b 0
)
rem 找 pythonw.exe：先常见 Anaconda / Miniconda 路径，再查 PATH
set "PYW="
for %%P in (
    "%USERPROFILE%\anaconda3\pythonw.exe"
    "%USERPROFILE%\miniconda3\pythonw.exe"
    "%LOCALAPPDATA%\anaconda3\pythonw.exe"
    "%LOCALAPPDATA%\miniconda3\pythonw.exe"
    "%LOCALAPPDATA%\Programs\Python\Python313\pythonw.exe"
    "%LOCALAPPDATA%\Programs\Python\Python312\pythonw.exe"
    "%LOCALAPPDATA%\Programs\Python\Python311\pythonw.exe"
    "C:/ProgramData/anaconda3/pythonw.exe"
    "C:/ProgramData/miniconda3/pythonw.exe"
) do (
    if not defined PYW if exist "%%~P" set "PYW=%%~P"
)
if not defined PYW (
    for /f "delims=" %%P in ('where pythonw 2^>nul') do (
        if not defined PYW set "PYW=%%P"
    )
)
if not defined PYW (
    echo [ERROR] 没找到 Python。请先安装 Python 3 或 Anaconda，或直接下载发行版 exe。
    pause
    exit /b 1
)
start "" "%PYW%" "%~dp0paper_exporter.pyw"
