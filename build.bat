@chcp 65001 >nul
@echo off
setlocal
cd /d "%~dp0"
if not exist .venv\Scripts\python.exe py -3.12 -m venv .venv
if not exist .venv\Scripts\python.exe goto fail
.venv\Scripts\python.exe -m pip install -r requirements.txt || goto fail
.venv\Scripts\python.exe -m PyInstaller --clean -y --onefile --windowed --name 数据治理价格匹配小工具v1.2.0 price.py || goto fail
echo Build complete. See dist.
pause
exit /b 0
:fail
echo Build failed. Check Python 3.12 and network access.
pause
exit /b 1
