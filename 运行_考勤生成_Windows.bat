@echo off
chcp 65001 >nul
cd /d "%~dp0"

echo 月度考勤生成程序
echo 程序会优先使用本文件夹里的 .venv；没有 .venv 时使用系统 Python 和内置依赖。
echo.

set PYTHON_CMD=py
if exist ".venv\attendance_venv_ready" (
  if exist ".venv\Scripts\python.exe" set PYTHON_CMD=".venv\Scripts\python.exe"
)
%PYTHON_CMD% generate_attendance.py
if errorlevel 1 (
  echo.
  echo 如果提示找不到 py，可以改用：python generate_attendance.py
)

echo.
pause
