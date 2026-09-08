#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
FormatConverters Studio v2.0 — 现代深色主题配置模块

提供统一的颜色方案、字体设置和 ttk 样式初始化。
使用 'clam' 作为基础 ttk 主题以获取最大程度的定制自由度。
"""

from __future__ import annotations

import tkinter as tk
from tkinter import ttk
from pathlib import Path
from typing import Tuple, Union

# ═══════════════════════════════════════════════════════════════
# 调色板
# ═══════════════════════════════════════════════════════════════
COLORS = {
    # 背景层级
    'bg_dark':      '#1a1a2e',     # 主窗口背景 — 深海军蓝
    'bg_card':      '#16213e',     # 卡片/面板背景
    'bg_input':     '#0f3460',     # 输入区域背景（列表、文本框）
    'bg_hover':     '#1a3a6a',     # 悬停状态

    # 强调色
    'accent':       '#0078d4',     # 主强调色（Microsoft Blue）
    'accent_hover': '#1a8cff',     # 强调色悬停
    'accent_light': '#4da6ff',     # 浅强调色（用于文字高亮）

    # 文字
    'text':         '#e0e0e0',     # 主要文字
    'text_dim':     '#8899aa',     # 次要/弱化文字
    'text_bright':  '#ffffff',     # 高亮文字

    # 语义色
    'success':      '#4caf50',     # 成功 — 绿色
    'warning':      '#ff9800',     # 警告 — 橙色
    'error':        '#f44336',     # 错误 — 红色

    # 辅助
    'border':       '#2a3a5a',     # 边框
    'scrollbar':    '#3a4a6a',     # 滚动条
    'tab_active':   '#0078d4',     # 活动标签页指示色
    'tab_inactive': '#16213e',     # 非活动标签页背景
}

# ═══════════════════════════════════════════════════════════════
# 字体配置
# ═══════════════════════════════════════════════════════════════
FONTS = {
    'family':      'Segoe UI',
    'family_zh':   'Microsoft YaHei',
    'size_title':  14,
    'size_normal': 10,
    'size_small':  9,
    'size_log':    9,
}


def get_font(
    size_key: str = 'size_normal',
    bold: bool = False,
) -> Union[Tuple[str, int], Tuple[str, int, str]]:
    """返回适用于 Tkinter 的字体元组。

    Parameters
    ----------
    size_key : str
        FONTS 中的大小键名，如 ``'size_normal'``, ``'size_title'``。
    bold : bool
        是否加粗。

    Returns
    -------
    tuple
        ``('Segoe UI', 10)`` 或 ``('Segoe UI', 10, 'bold')``。
    """
    size = FONTS.get(size_key, FONTS['size_normal'])
    family = FONTS['family']
    if bold:
        return (family, size, 'bold')
    return (family, size)


# ═══════════════════════════════════════════════════════════════
# 主题应用
# ═══════════════════════════════════════════════════════════════

def apply_dark_theme(root: tk.Tk) -> None:
    """将深色主题应用到 *root* 窗口及其全局 ttk.Style。

    - 使用 ``'clam'`` 作为基础 ttk 主题（允许自由定制各控件颜色）。
    - 覆盖所有常用 ttk 控件：TFrame, TLabel, TButton, TRadiobutton,
      TCheckbutton, TLabelframe, TProgressbar, TNotebook 等。
    - 同时配置 tk.Listbox / tk.Text 的默认选项。
    - 尝试设置窗口图标（如存在）。
    """
    C = COLORS
    font_normal = get_font('size_normal')
    font_small = get_font('size_small')
    font_title = get_font('size_title', bold=True)

    # --- 根窗口 ---
    root.configure(bg=C['bg_dark'])
    root.option_add('*Font', font_normal)

    # --- tk 原生控件默认值 ---
    root.option_add('*Listbox.background', C['bg_input'])
    root.option_add('*Listbox.foreground', C['text'])
    root.option_add('*Listbox.selectBackground', C['accent'])
    root.option_add('*Listbox.selectForeground', C['text_bright'])
    root.option_add('*Listbox.highlightThickness', 0)
    root.option_add('*Listbox.borderWidth', 0)
    root.option_add('*Listbox.relief', 'flat')
    root.option_add('*Listbox.font', font_normal)

    root.option_add('*Text.background', C['bg_input'])
    root.option_add('*Text.foreground', C['text'])
    root.option_add('*Text.insertBackground', C['accent_light'])
    root.option_add('*Text.selectBackground', C['accent'])
    root.option_add('*Text.selectForeground', C['text_bright'])
    root.option_add('*Text.highlightThickness', 0)
    root.option_add('*Text.borderWidth', 0)
    root.option_add('*Text.relief', 'flat')
    root.option_add('*Text.font', get_font('size_log'))

    # --- ttk 样式 ---
    style = ttk.Style(root)
    style.theme_use('clam')

    # TFrame
    style.configure('TFrame', background=C['bg_dark'])

    # Card.TFrame — 用于卡片区域
    style.configure('Card.TFrame', background=C['bg_card'])

    # TLabel
    style.configure(
        'TLabel',
        background=C['bg_dark'],
        foreground=C['text'],
        font=font_normal,
    )
    style.configure(
        'Title.TLabel',
        background=C['bg_dark'],
        foreground=C['text_bright'],
        font=font_title,
    )
    style.configure(
        'Dim.TLabel',
        background=C['bg_dark'],
        foreground=C['text_dim'],
        font=font_small,
    )
    style.configure(
        'Status.TLabel',
        background=C['bg_card'],
        foreground=C['text_dim'],
        font=font_small,
        padding=(8, 4),
    )
    style.configure(
        'Progress.TLabel',
        background=C['bg_dark'],
        foreground=C['accent_light'],
        font=font_small,
    )

    # TButton
    style.configure(
        'TButton',
        background=C['accent'],
        foreground=C['text_bright'],
        borderwidth=0,
        focusthickness=0,
        font=font_normal,
        padding=(14, 6),
    )
    style.map(
        'TButton',
        background=[
            ('active', C['accent_hover']),
            ('disabled', C['border']),
        ],
        foreground=[
            ('disabled', C['text_dim']),
        ],
    )

    # Secondary.TButton — 次要操作按钮
    style.configure(
        'Secondary.TButton',
        background=C['bg_card'],
        foreground=C['text'],
        borderwidth=1,
        padding=(12, 5),
    )
    style.map(
        'Secondary.TButton',
        background=[
            ('active', C['bg_hover']),
            ('disabled', C['border']),
        ],
        foreground=[
            ('disabled', C['text_dim']),
        ],
    )

    # Danger.TButton — 危险/取消操作按钮（红色调）
    style.configure(
        'Danger.TButton',
        background=C['error'],
        foreground=C['text_bright'],
        borderwidth=0,
        focusthickness=0,
        font=font_normal,
        padding=(14, 6),
    )
    style.map(
        'Danger.TButton',
        background=[
            ('active', '#d32f2f'),
            ('disabled', C['border']),
        ],
        foreground=[
            ('disabled', C['text_dim']),
        ],
    )

    # TRadiobutton
    style.configure(
        'TRadiobutton',
        background=C['bg_dark'],
        foreground=C['text'],
        indicatorcolor=C['bg_input'],
        font=font_normal,
        focusthickness=0,
    )
    style.map(
        'TRadiobutton',
        background=[('active', C['bg_dark'])],
        foreground=[('active', C['accent_light'])],
        indicatorcolor=[('selected', C['accent'])],
    )

    # TCheckbutton
    style.configure(
        'TCheckbutton',
        background=C['bg_dark'],
        foreground=C['text'],
        indicatorcolor=C['bg_input'],
        font=font_normal,
        focusthickness=0,
    )
    style.map(
        'TCheckbutton',
        background=[('active', C['bg_dark'])],
        foreground=[('active', C['accent_light'])],
        indicatorcolor=[('selected', C['accent'])],
    )

    # TLabelframe
    style.configure(
        'TLabelframe',
        background=C['bg_dark'],
        foreground=C['text'],
        bordercolor=C['border'],
        borderwidth=1,
        relief='groove',
    )
    style.configure(
        'TLabelframe.Label',
        background=C['bg_dark'],
        foreground=C['text_dim'],
        font=font_small,
    )

    # Horizontal.TProgressbar
    style.configure(
        'Horizontal.TProgressbar',
        troughcolor=C['bg_card'],
        background=C['accent'],
        borderwidth=0,
        thickness=8,
    )

    # TNotebook
    style.configure(
        'TNotebook',
        background=C['bg_dark'],
        borderwidth=0,
        tabmargins=(4, 4, 0, 0),
    )
    style.configure(
        'TNotebook.Tab',
        background=C['tab_inactive'],
        foreground=C['text_dim'],
        font=font_normal,
        padding=(18, 8),
        borderwidth=0,
    )
    style.map(
        'TNotebook.Tab',
        background=[
            ('selected', C['tab_active']),
            ('active', C['bg_hover']),
        ],
        foreground=[
            ('selected', C['text_bright']),
            ('active', C['text']),
        ],
    )

    # TScrollbar
    style.configure(
        'Vertical.TScrollbar',
        background=C['scrollbar'],
        troughcolor=C['bg_card'],
        borderwidth=0,
        arrowcolor=C['text_dim'],
    )
    style.map(
        'Vertical.TScrollbar',
        background=[('active', C['accent'])],
    )

    # TSeparator
    style.configure(
        'TSeparator',
        background=C['border'],
    )

    # TPanedwindow
    style.configure(
        'TPanedwindow',
        background=C['bg_dark'],
    )

    # --- 窗口图标 ---
    _try_set_icon(root)


def _try_set_icon(root: tk.Tk) -> None:
    """尝试为窗口设置图标（.ico 文件）。支持 PyInstaller 打包环境与源码运行环境。"""
    try:
        import sys
        icon_candidates = []
        # 1. PyInstaller 打包解压目录
        if getattr(sys, 'frozen', False) and hasattr(sys, '_MEIPASS'):
            meipass_dir = Path(sys._MEIPASS)
            icon_candidates.append(meipass_dir / 'icon.ico')
            icon_candidates.append(meipass_dir / 'assets' / 'icon.ico')

        # 2. 源码运行环境
        base_dir = Path(__file__).resolve().parent.parent
        icon_candidates.extend([
            base_dir / 'assets' / 'icon.ico',
            base_dir / 'icon.ico',
        ])

        for icon_path in icon_candidates:
            if icon_path.is_file():
                root.iconbitmap(str(icon_path))
                return
    except Exception:
        pass  # 图标不是必需的，静默忽略
