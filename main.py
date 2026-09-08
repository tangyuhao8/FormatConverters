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
import time
import tkinter as tk
from tkinter import ttk, messagebox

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


def _apply_dwm_dark_titlebar(root: tk.Tk) -> None:
    """为 Windows 10/11 窗口标题栏启用 DWM 深色沉浸式模式。"""
    try:
        import ctypes
        from ctypes import c_int, byref, sizeof
        root.update_idletasks()
        hwnd = ctypes.windll.user32.GetAncestor(root.winfo_id(), 3) or root.winfo_id()
        val = c_int(1)
        # 20: DWMWA_USE_IMMERSIVE_DARK_MODE (Windows 11 / Windows 10 20H1+)
        # 19: DWMWA_USE_IMMERSIVE_DARK_MODE_OLD (Windows 10 1809-1909)
        res = ctypes.windll.dwmapi.DwmSetWindowAttribute(
            hwnd, 20, byref(val), sizeof(val)
        )
        if res != 0:
            ctypes.windll.dwmapi.DwmSetWindowAttribute(
                hwnd, 19, byref(val), sizeof(val)
            )
    except Exception:
        pass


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

    # 2. 应用现代暗色主题与 DWM 沉浸式深色标题栏
    apply_dark_theme(root)
    _apply_dwm_dark_titlebar(root)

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

    # 6. 窗口关闭安全拦截与保存设置
    def _on_closing():
        tabs = [tab_word, tab_ppt, tab_excel, tab_txt]
        converting_tabs = [t for t in tabs if getattr(t, 'is_converting', False)]
        if converting_tabs:
            confirm = messagebox.askyesno(
                "正在转换中",
                "当前有文件正在转换中，强制关闭可能中断任务并在后台残留 Office 进程。\n\n是否确认退出？",
                parent=root,
            )
            if not confirm:
                return
            # 用户确认退出：触发所有运行中任务的取消
            for t in converting_tabs:
                try:
                    t._on_cancel_convert()
                except Exception:
                    pass

            # 允许转换器安全退出与释放 COM，避免后台残留 Office 进程
            start_wait = time.perf_counter()
            while any(getattr(t, 'is_converting', False) for t in converting_tabs):
                if time.perf_counter() - start_wait > 3.0:
                    break
                try:
                    root.update()
                except Exception:
                    break
                time.sleep(0.05)

            for t in converting_tabs:
                if hasattr(t, 'wait_until_stopped'):
                    try:
                        t.wait_until_stopped(timeout=1.0)
                    except Exception:
                        pass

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
