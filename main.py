#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
FormatConverters Studio v3.0 — 统一桌面转换套件主程序入口

整合了 Word 转 PDF、PPT 转 PDF、Excel 转 PDF、TXT 转 Markdown 等全套工具，
采用现代深色主题界面，支持拖放输入、自定义输出路径、多线程转换与资源管理器联动。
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

from ui.theme import apply_dark_theme
from ui.tab_word import WordTab
from ui.tab_ppt import PPTTab
from ui.tab_excel import ExcelTab
from ui.tab_txt import TxtTab


def main():
    # 1. 初始化主窗口 (支持 DnD 则使用 TkinterDnD.Tk)
    if HAS_DND:
        root = TkinterDnD.Tk()
    else:
        root = tk.Tk()

    root.title("FormatConverters Studio v3.0")
    
    # 设置主窗口大小与最小尺寸（响应用户诉求：增大初始弹出的窗口尺寸）
    window_width = 1000
    window_height = 720
    root.geometry(f"{window_width}x{window_height}")
    root.minsize(860, 600)

    # 居中显示窗口
    try:
        screen_width = root.winfo_screenwidth()
        screen_height = root.winfo_screenheight()
        x = (screen_width - window_width) // 2
        y = (screen_height - window_height) // 2
        root.geometry(f"{window_width}x{window_height}+{x}+{y}")
    except Exception:
        pass

    # 2. 应用现代暗色主题
    apply_dark_theme(root)

    # 3. 创建顶层标题栏/横幅
    frm_header = ttk.Frame(root, style='TFrame')
    frm_header.pack(fill='x', padx=16, pady=(12, 4))
    
    lbl_title = ttk.Label(frm_header, text="FormatConverters Studio", style='Title.TLabel')
    lbl_title.pack(side='left')
    
    lbl_version = ttk.Label(frm_header, text="v3.0 全能版", style='Dim.TLabel')
    lbl_version.pack(side='left', padx=8, pady=(6, 0))

    # 4. 创建选项卡管理器
    notebook = ttk.Notebook(root)
    notebook.pack(fill='both', expand=True, padx=12, pady=(4, 12))

    # 5. 加载各个功能标签页
    tab_word = WordTab(notebook, dnd_available=HAS_DND)
    tab_ppt = PPTTab(notebook, dnd_available=HAS_DND)
    tab_excel = ExcelTab(notebook, dnd_available=HAS_DND)
    tab_txt = TxtTab(notebook, dnd_available=HAS_DND)

    notebook.add(tab_word, text=" Word 转换 ")
    notebook.add(tab_ppt, text=" PPT 转换 ")
    notebook.add(tab_excel, text=" Excel 转换 ")
    notebook.add(tab_txt, text=" TXT 整理 ")

    # 6. 开启主循环
    root.mainloop()


if __name__ == '__main__':
    # 解决 Windows 10/11 的 DPI 缩放模糊问题
    try:
        from ctypes import windll
        windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass

    main()
