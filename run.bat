@echo off
setlocal
chcp 65001 >nul
cd /d "%~dp0"

if not exist ".venv\Scripts\python.exe" (
    where python >nul 2>nul
    if errorlevel 1 (
        echo 未找到 Python，请先安装 Python 3.10 或更高版本。
        exit /b 1
    )
    python -m venv .venv
    if errorlevel 1 exit /b %errorlevel%
)

".venv\Scripts\python.exe" -c "import PyQt6, pandas, openpyxl, requests, xlrd" >nul 2>nul
if errorlevel 1 (
    ".venv\Scripts\python.exe" -m pip install -r requirements.txt
    if errorlevel 1 exit /b %errorlevel%
)

if not exist ".env" (
    copy ".env.example" ".env" >nul
    echo 已创建 .env，请先填写 API 地址和密钥，然后再次运行 run.bat。
    exit /b 1
)

".venv\Scripts\python.exe" "和金整合.py"
