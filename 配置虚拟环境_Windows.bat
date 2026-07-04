@echo off
chcp 65001 >nul
cd /d "%~dp0"

echo 正在配置本地虚拟环境...
py setup_environment.py
if errorlevel 1 (
  echo.
  echo 如果提示找不到 py，可以改用：python setup_environment.py
)

echo.
pause
