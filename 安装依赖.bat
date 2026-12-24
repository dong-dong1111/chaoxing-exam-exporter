@echo off
setlocal enabledelayedexpansion
cd /d "%~dp0"
set "PY="
for %%P in (
    "%USERPROFILE%\anaconda3\python.exe"
    "%USERPROFILE%\miniconda3\python.exe"
    "%LOCALAPPDATA%\anaconda3\python.exe"
    "%LOCALAPPDATA%\miniconda3\python.exe"
    "%LOCALAPPDATA%\Programs\Python\Python313\python.exe"
    "%LOCALAPPDATA%\Programs\Python\Python312\python.exe"
    "%LOCALAPPDATA%\Programs\Python\Python311\python.exe"
    "C:/ProgramData/anaconda3/python.exe"
    "C:/ProgramData/miniconda3/python.exe"
) do (
    if not defined PY if exist "%%~P" set "PY=%%~P"
)
if not defined PY (
    for /f "delims=" %%P in ('where python 2^>nul') do (
        if not defined PY set "PY=%%P"
    )
)
if not defined PY (
    echo [ERROR] 没找到 Python。请先安装 Python 3 或 Anaconda。
    pause
    exit /b 1
)
echo Using: "%PY%"
"%PY%" -m pip install -r "%~dp0requirements.txt"
echo.
echo 依赖安装完成，之后双击「一键导出试题.bat」即可使用。
pause
