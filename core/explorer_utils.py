#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
FormatConverters Studio v2.0 — 资源管理器工具模块

提供 Windows 资源管理器集成功能：
- 通过 Shell.Application COM 打开资源管理器窗口并多选文件
- 打开输出目录
- 按目录分组多选生成文件

兼容中文路径、空格、OneDrive 等特殊路径。
"""

import os
import time
import subprocess
from pathlib import Path
from typing import Callable, List, Optional, Set


def select_in_explorer_via_com(dir_path: str, file_names: list) -> bool:
    """通过 Shell.Application COM 打开/附着到资源管理器窗口，并多选指定文件。

    工作流程：
    1. 优先尝试附着到已打开的资源管理器窗口（路径大小写不敏感匹配）；
    2. 若未找到已有窗口，则新开窗口并等待其出现（最长 6 秒）；
    3. 在窗口中逐个选中指定文件（累加选择）。

    对中文路径、空格路径、OneDrive 路径均友好。

    Args:
        dir_path: 目标目录的完整路径。
        file_names: 需要选中的文件名列表（不含目录前缀）。

    Returns:
        True 如果至少成功选中了 1 个文件，否则 False。
    """
    import pythoncom
    from win32com.client import Dispatch

    target = os.path.normcase(dir_path)
    pythoncom.CoInitialize()
    try:
        shell = Dispatch("Shell.Application")

        # ---- 第一步：尝试命中已打开的资源管理器窗口 ----
        win = _find_existing_explorer_window(shell, target)

        # ---- 第二步：未命中则新建窗口并等待出现 ----
        if win is None:
            shell.Explore(dir_path)
            win = _wait_for_explorer_window(shell, target, max_wait_seconds=6.0)

        if win is None:
            return False

        view = win.Document
        ns = shell.NameSpace(dir_path)
        if not view or not ns:
            return False

        # ---- 第三步：逐个多选文件（SVSI_SELECT = 1，可累加） ----
        selected = 0
        for name in file_names:
            try:
                item = ns.ParseName(name)
                if item is not None:
                    view.SelectItem(item, 1)
                    selected += 1
            except Exception:
                pass

        return selected > 0
    finally:
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass


def _find_existing_explorer_window(shell, target_normcase: str):
    """在已打开的资源管理器窗口中查找目标目录（最多探测 1 秒）。

    Args:
        shell: Shell.Application COM 对象。
        target_normcase: 经过 os.path.normcase 处理的目标路径。

    Returns:
        匹配的窗口对象，或 None。
    """
    try:
        for _ in range(10):
            try:
                for w in shell.Windows():
                    try:
                        p = w.Document.Folder.Self.Path
                        if p and os.path.normcase(p) == target_normcase:
                            return w
                    except Exception:
                        pass
            except Exception:
                break
            time.sleep(0.1)
    except Exception:
        pass
    return None


def _wait_for_explorer_window(shell, target_normcase: str,
                               max_wait_seconds: float = 6.0):
    """等待新打开的资源管理器窗口出现。

    Args:
        shell: Shell.Application COM 对象。
        target_normcase: 经过 os.path.normcase 处理的目标路径。
        max_wait_seconds: 最长等待时间（秒）。

    Returns:
        匹配的窗口对象，或 None。
    """
    iterations = int(max_wait_seconds / 0.1)
    for _ in range(iterations):
        time.sleep(0.1)
        try:
            for w in shell.Windows():
                try:
                    p = w.Document.Folder.Self.Path
                    if p and os.path.normcase(p) == target_normcase:
                        return w
                except Exception:
                    pass
        except Exception:
            pass
    return None


def open_output_dirs(dirs: Set[str], fallback_files: list,
                     log_cb: Callable[[str], None]) -> None:
    """打开输出目录。

    如果 dirs 为空，则自动退化为打开 fallback_files 中各文件的父目录。
    最多同时打开 10 个目录，避免弹出过多窗口。

    Args:
        dirs: 已记录的输出目录路径集合。
        fallback_files: 备选文件列表（当 dirs 为空时取其父目录）。
        log_cb: 日志回调函数。
    """
    target_dirs = set(dirs)

    # 退化：没有输出目录时使用源文件父目录
    if not target_dirs:
        log_cb("未记录到本次新生成的文件，退化为打开源文件所在目录。")
        for f in fallback_files:
            try:
                target_dirs.add(str(Path(f).parent))
            except Exception:
                pass

    if not target_dirs:
        log_cb("没有可打开的目录。")
        return

    opened = 0
    for d in list(target_dirs)[:10]:
        try:
            os.startfile(d)
            opened += 1
        except Exception as e:
            log_cb(f"打开目录失败：{d} -> {e}")

    if opened == 0:
        log_cb("所有目录均打开失败，请查看日志。")
    elif opened < len(target_dirs):
        log_cb(f"提示：目录较多，仅打开前 {opened} 个。")
    else:
        log_cb(f"已打开 {opened} 个输出目录。")


def select_generated_files(generated_files: list,
                           log_cb: Callable[[str], None]) -> None:
    """按父目录分组，打开资源管理器窗口并多选本次生成的文件。

    对每个目录分组，先尝试 Shell.Application COM 多选；
    若 COM 多选失败，则退化为 ``explorer /select,`` 单选第一个文件。

    Args:
        generated_files: 本次生成的文件完整路径列表。
        log_cb: 日志回调函数。
    """
    if not generated_files:
        log_cb("本次未生成新文件，无法打开并选中。")
        return

    # 按父目录分组：{dir_path: [filename1, filename2, ...]}
    groups = {}  # type: dict[str, list[str]]
    for f in generated_files:
        p = Path(f)
        groups.setdefault(str(p.parent), []).append(p.name)

    log_cb(f"准备打开并多选：{len(groups)} 个目录，共 {len(generated_files)} 个文件")

    for dir_path, file_names in groups.items():
        log_cb(f"处理目录：{dir_path}（{len(file_names)} 个文件）")
        ok = False
        try:
            ok = select_in_explorer_via_com(dir_path, file_names)
        except Exception as e:
            log_cb(f"COM 多选异常：{dir_path} -> {e}")

        if ok:
            log_cb(f"✅ 已在资源管理器中多选：{dir_path}")
        else:
            # 退化：至少用 explorer /select 选中第一个文件
            first_file = str(Path(dir_path) / file_names[0])
            log_cb(f"⚠️ 多选失败，退化为单选：{first_file}")
            try:
                subprocess.Popen(["explorer", f"/select,{first_file}"])
            except Exception as ee:
                log_cb(f"退化单选也失败：{first_file} -> {ee}")


# 为了兼容 UI 标签页中的旧导入命名，提供别名
open_directories = open_output_dirs
select_files_in_explorer = select_generated_files

