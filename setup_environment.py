#!/usr/bin/env python3
"""Create a local virtual environment for the attendance generator.

This setup is offline-friendly. It does not download packages from the
internet and does not require pip. It creates `.venv` and points the venv to
the bundled `_vendor` dependency folder.
"""

from __future__ import annotations

import os
import subprocess
import sys
import venv
from pathlib import Path


APP_DIR = Path(__file__).resolve().parent
VENV_DIR = APP_DIR / ".venv"
VENDOR_DIR = APP_DIR / "_vendor"
READY_FILE = VENV_DIR / "attendance_venv_ready"


def venv_python() -> Path:
    if os.name == "nt":
        return VENV_DIR / "Scripts" / "python.exe"
    return VENV_DIR / "bin" / "python"


def venv_site_packages() -> Path:
    if os.name == "nt":
        return VENV_DIR / "Lib" / "site-packages"
    version = f"python{sys.version_info.major}.{sys.version_info.minor}"
    return VENV_DIR / "lib" / version / "site-packages"


def main() -> None:
    if not VENDOR_DIR.exists():
        raise SystemExit(f"找不到内置依赖目录：{VENDOR_DIR}")

    print("正在创建本地虚拟环境 .venv ...")
    # with_pip=False keeps setup fully offline and avoids platform-specific
    # ensurepip failures. Dependencies are loaded from _vendor through a .pth.
    venv.EnvBuilder(with_pip=False, clear=False).create(VENV_DIR)

    python = venv_python()
    site_packages = venv_site_packages()
    site_packages.mkdir(parents=True, exist_ok=True)
    pth_file = site_packages / "attendance_vendor.pth"
    pth_file.write_text(str(VENDOR_DIR.resolve()) + "\n", encoding="utf-8")

    test = subprocess.run(
        [str(python), "-c", "import openpyxl; print('ok')"],
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
        check=False,
    )
    if test.returncode == 0:
        READY_FILE.write_text("ready\n", encoding="utf-8")
        print("虚拟环境配置完成，并已验证可用。")
    else:
        if READY_FILE.exists():
            READY_FILE.unlink()
        print("虚拟环境已创建，但当前 Python 环境无法启动该 .venv。")
        print("不用担心，运行脚本会自动改用系统 Python 和 _vendor 内置依赖。")

    print(f"Python：{python}")
    print(f"内置依赖：{VENDOR_DIR.resolve()}")
    print("如果虚拟环境可用，双击运行脚本会优先使用它。")


if __name__ == "__main__":
    main()
