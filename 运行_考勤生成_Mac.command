#!/bin/bash

cd "$(dirname "$0")" || exit 1

echo "月度考勤生成程序"
echo "程序会优先使用本文件夹里的 .venv；没有 .venv 时使用系统 Python 和内置依赖。"
echo

if [ -f ".venv/attendance_venv_ready" ] && [ -x ".venv/bin/python" ]; then
  ".venv/bin/python" generate_attendance.py
else
  python3 generate_attendance.py
fi

echo
echo "按回车键关闭窗口。"
read -r || true
