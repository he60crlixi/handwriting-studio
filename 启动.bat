@echo off
chcp 65001 >nul
title 手写工坊 · 本地版
cd /d "%~dp0"

set PY=python
where python >nul 2>nul
if errorlevel 1 (
    set PY=py
)

"%PY%" -c "import PIL, numpy" >nul 2>nul
if errorlevel 1 (
    echo 检测到缺少依赖（Pillow / numpy），正在自动安装...
    "%PY%" -m pip install -r requirements.txt
)

echo ============================================
echo   手写工坊 · 本地版
echo   启动后浏览器会自动打开
echo   关闭此窗口即停止服务
echo ============================================
echo.

start "" http://127.0.0.1:8765/
"%PY%" server.py --port 8765
pause
