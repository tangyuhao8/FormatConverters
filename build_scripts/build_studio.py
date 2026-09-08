#!/usr/bin/env python3
# -*- coding: utf-8 -*-
r"""
FormatConverters Studio v2.0 — 自动化打包脚本

自动检测 tkinterdnd2 依赖，构造 PyInstaller 参数，
将 main.py 打包为单文件 .exe，并将其复制到 t:\Software\ 根目录。
"""

import os
import sys
import shutil
import subprocess
from pathlib import Path

# 项目根目录与 build_scripts 目录
SCRIPT_DIR = Path(__file__).parent.resolve()
ROOT_DIR = SCRIPT_DIR.parent
DIST_DIR = ROOT_DIR / "dist"
BUILD_DIR = ROOT_DIR / "build"
OUTPUT_EXE = Path("T:/Software/FormatConvertersStudio.exe")

def locate_tkdnd() -> str:
    """定位 tkinterdnd2 的 tkdnd 依赖目录。"""
    try:
        import tkinterdnd2
        dnd_path = Path(tkinterdnd2.__file__).parent / "tkdnd"
        if dnd_path.is_dir():
            print(f"找到 tkinterdnd2 tkdnd 目录: {dnd_path}")
            return str(dnd_path)
    except ImportError:
        print("警告: 未检测到 tkinterdnd2，将作为不含拖放功能的常规 GUI 打包。")
    return ""

def clean_previous_builds():
    """清理先前的构建临时目录。"""
    for folder in [DIST_DIR, BUILD_DIR]:
        if folder.exists():
            try:
                shutil.rmtree(folder)
                print(f"已清理旧的构建目录: {folder}")
            except Exception as e:
                print(f"清理构建目录 {folder} 失败: {e}")

def run_pyinstaller():
    """运行 PyInstaller 打包。"""
    # 基础打包参数
    cmd = [
        "pyinstaller",
        "--noconsole",
        "--onefile",
        "--name=FormatConvertersStudio",
        f"--icon={ROOT_DIR / 'icon.ico'}",
        "--clean",
    ]

    # 添加 tkinterdnd2 依赖数据
    tkdnd_dir = locate_tkdnd()
    if tkdnd_dir:
        # 在 Windows 下, PyInstaller add-data 的格式为 "源路径;目标子路径"
        cmd.append(f"--add-data={tkdnd_dir}{os.path.pathsep}tkinterdnd2/tkdnd")

    # 添加 icon.ico 资源数据
    icon_path = ROOT_DIR / "icon.ico"
    if icon_path.is_file():
        cmd.append(f"--add-data={icon_path}{os.path.pathsep}.")

    # 指定主入口
    cmd.append(str(ROOT_DIR / "main.py"))

    print(f"执行打包命令: {' '.join(cmd)}")
    
    # 运行 PyInstaller
    res = subprocess.run(cmd, cwd=str(ROOT_DIR))
    if res.returncode == 0:
        print("PyInstaller 打包成功！")
        return True
    else:
        print(f"PyInstaller 打包失败，退出码: {res.returncode}")
        return False

def copy_to_software():
    r"""将打包生成的 exe 复制到 T:\Software 目录下。"""
    generated_exe = DIST_DIR / "FormatConvertersStudio.exe"
    if not generated_exe.is_file():
        print(f"错误: 未找到生成的 exe 文件: {generated_exe}")
        return False

    # 确保目标文件夹存在
    OUTPUT_EXE.parent.mkdir(parents=True, exist_ok=True)

    try:
        # 如果目标文件已存在且处于打开状态，尝试覆盖会失败
        if OUTPUT_EXE.exists():
            try:
                OUTPUT_EXE.unlink()
            except PermissionError:
                print(f"错误: 目标文件 {OUTPUT_EXE} 似乎被占用，请先关闭正在运行的程序。")
                return False

        shutil.copy2(generated_exe, OUTPUT_EXE)
        print(f"成功将 exe 复制到目标位置: {OUTPUT_EXE}")
        return True
    except Exception as e:
        print(f"复制 exe 到 {OUTPUT_EXE} 失败: {e}")
        return False

def main():
    print("FormatConverters Studio v2.0 自动打包流程启动...")
    
    # 1. 清理
    clean_previous_builds()
    
    # 2. 运行 PyInstaller
    if not run_pyinstaller():
        sys.exit(1)
        
    # 3. 复制成果
    if copy_to_software():
        print("[SUCCESS] 所有构建任务圆满完成！")
    else:
        print("[WARNING] 打包成功但复制成果失败，请检查 T:\\Software 是否有写入权限或进程占用。")
        sys.exit(1)

if __name__ == "__main__":
    main()

