#!/bin/bash

cd "$(dirname "$0")" || exit 1

echo "正在配置本地虚拟环境..."
python3 setup_environment.py

echo
echo "按回车键关闭窗口。"
read -r || true
