#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
FormatConverters Studio v4.0 — 统一桌面转换套件主程序入口

整合了 Word 转 PDF、PPT 转 PDF、Excel 转 PDF、TXT 转 Markdown 等全套工具，
采用现代深色主题界面，支持拖放输入、自定义输出路径、多线程转换与资源管理器联动。

v4.0 新增：
- 用户设置持久化（窗口位置/尺寸、各标签页偏好）
- 转换中取消按钮
- 覆盖已有文件开关
- 日志分色渲染
- 添加文件夹按钮
- 列表排序上移/下移
- 单文件超时保护
- COM 转换重试机制
- 转换完成系统通知
"""

import sys
import tkinter as tk
from tkinter import ttk

# 尝试支持拖放 (TkinterDnD2)
try:
    from tkinterdnd2 import TkinterDnD
    HAS_DND = True
except ImportError:
    HAS_DND = False

from core.settings import SettingsManager
from ui.theme import apply_dark_theme
from ui.tab_word import WordTab
from ui.tab_ppt import PPTTab
from ui.tab_excel import ExcelTab
from ui.tab_txt import TxtTab


def main():
    # 0. 加载用户设置
    settings = SettingsManager()
    settings.load()

    # 1. 初始化主窗口 (支持 DnD 则使用 TkinterDnD.Tk)
    if HAS_DND:
        root = TkinterDnD.Tk()
    else:
        root = tk.Tk()

    root.title("FormatConverters Studio v4.0")

    # 设置主窗口大小与最小尺寸
    default_width = 1000
    default_height = 720
    saved_geometry = settings.get('geometry', '')

    if saved_geometry:
        try:
            root.geometry(saved_geometry)
        except Exception:
            root.geometry(f"{default_width}x{default_height}")
    else:
        root.geometry(f"{default_width}x{default_height}")

    root.minsize(860, 600)

    # 居中显示窗口（仅在没有保存几何信息时）
    if not saved_geometry:
        try:
            screen_width = root.winfo_screenwidth()
            screen_height = root.winfo_screenheight()
            x = (screen_width - default_width) // 2
            y = (screen_height - default_height) // 2
            root.geometry(f"{default_width}x{default_height}+{x}+{y}")
        except Exception:
            pass

    # 2. 应用现代暗色主题
    apply_dark_theme(root)

    # 3. 创建顶层标题栏/横幅
    frm_header = ttk.Frame(root, style='TFrame')
    frm_header.pack(fill='x', padx=16, pady=(12, 4))

    lbl_title = ttk.Label(frm_header, text="FormatConverters Studio", style='Title.TLabel')
    lbl_title.pack(side='left')

    lbl_version = ttk.Label(frm_header, text="v4.0", style='Dim.TLabel')
    lbl_version.pack(side='left', padx=8, pady=(6, 0))

    # 4. 创建选项卡管理器
    notebook = ttk.Notebook(root)
    notebook.pack(fill='both', expand=True, padx=12, pady=(4, 12))

    # 5. 加载各个功能标签页（传入 settings）
    tab_word = WordTab(notebook, dnd_available=HAS_DND, settings=settings)
    tab_ppt = PPTTab(notebook, dnd_available=HAS_DND, settings=settings)
    tab_excel = ExcelTab(notebook, dnd_available=HAS_DND, settings=settings)
    tab_txt = TxtTab(notebook, dnd_available=HAS_DND, settings=settings)

    notebook.add(tab_word, text=" Word 转换 ")
    notebook.add(tab_ppt, text=" PPT 转换 ")
    notebook.add(tab_excel, text=" Excel 转换 ")
    notebook.add(tab_txt, text=" TXT 整理 ")

    # 6. 窗口关闭时保存设置
    def _on_closing():
        try:
            settings.set('geometry', root.geometry())
            tab_word.save_settings()
            tab_ppt.save_settings()
            tab_excel.save_settings()
            tab_txt.save_settings()
            settings.save()
        except Exception:
            pass
        root.destroy()

    root.protocol('WM_DELETE_WINDOW', _on_closing)

    # 7. 开启主循环
    root.mainloop()


if __name__ == '__main__':
    # 解决 Windows 10/11 的 DPI 缩放模糊问题
    try:
        from ctypes import windll
        windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass

    main()
