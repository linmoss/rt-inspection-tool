@echo off
chcp 65001 >nul
cd /d "%~dp0"
python app.py
if errorlevel 1 (
  echo 启动失败，请先安装 Python 3.10+ 及依赖：pip install -r requirements.txt
)
pause
