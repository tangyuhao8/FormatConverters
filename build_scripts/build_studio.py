#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""将 FormatConverters Studio 打包为项目根目录下的单文件 EXE。"""

import os
import subprocess
import sys
from pathlib import Path
from tempfile import TemporaryDirectory


ROOT_DIR = Path(__file__).resolve().parents[1]
BUILD_DIR = ROOT_DIR / "build"
OUTPUT_EXE = ROOT_DIR / "FormatConvertersStudio.exe"


def locate_tkdnd() -> Path | None:
    """定位 tkinterdnd2 的 tkdnd 依赖目录。"""
    try:
        import tkinterdnd2
    except ImportError:
        print("警告: 未检测到 tkinterdnd2，将作为不含拖放功能的常规 GUI 打包。")
        return None

    dnd_path = Path(tkinterdnd2.__file__).parent / "tkdnd"
    if dnd_path.is_dir():
        return dnd_path
    return None


def run_pyinstaller(staging: Path) -> None:
    """在本次构建的临时目录中生成 EXE。"""
    icon_path = ROOT_DIR / "icon.ico"
    cmd = [
        sys.executable, "-m", "PyInstaller",
        "--noconsole",
        "--onefile",
        f"--name={OUTPUT_EXE.stem}",
        f"--icon={icon_path}",
        f"--workpath={staging / 'work'}",
        f"--specpath={staging}",
        f"--distpath={staging}",
        f"--add-data={icon_path}{os.pathsep}.",
    ]

    tkdnd_dir = locate_tkdnd()
    if tkdnd_dir:
        cmd.append(f"--add-data={tkdnd_dir}{os.path.pathsep}tkinterdnd2/tkdnd")

    cmd.append(str(ROOT_DIR / "main.py"))
    subprocess.run(cmd, cwd=ROOT_DIR, check=True)


def main() -> int:
    try:
        BUILD_DIR.mkdir(parents=True, exist_ok=True)
        with TemporaryDirectory(prefix="studio-", dir=BUILD_DIR) as directory:
            staging = Path(directory)
            run_pyinstaller(staging)
            (staging / OUTPUT_EXE.name).replace(OUTPUT_EXE)
    except subprocess.CalledProcessError as error:
        print(f"PyInstaller 打包失败，退出码: {error.returncode}", file=sys.stderr)
        return error.returncode
    except OSError as error:
        print(f"无法更新 {OUTPUT_EXE}: {error}", file=sys.stderr)
        return 1

    print(f"打包完成: {OUTPUT_EXE}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
