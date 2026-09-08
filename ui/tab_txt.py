#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
FormatConverters Studio v5.0 — TXT 转 Markdown 整理标签页

继承 BaseConverterTab，增加 TXT 特有的功能：
- 排版模式选择（直接复制 / 保留换行 / 合并段内换行）
- 自动识别章节标题开关
- 实时预览面板（水平分栏）
- 纯 Python 转换（无 COM、无超时保护）
"""

from __future__ import annotations

import threading
from pathlib import Path
from tkinter import ttk
import tkinter as tk

from ui.base_tab import BaseConverterTab
from ui.theme import COLORS, get_font


class TxtTab(BaseConverterTab):
    """TXT → Markdown 批量整理标签页。"""

    ACCEPTED_EXTENSIONS = ('.txt',)
    OUTPUT_SUFFIX = '.md'
    SETTINGS_PREFIX = 'txt_'
    FILE_TYPE_LABEL = '文本文件'
    CONVERT_VERB = '整理'
    FILE_DIALOG_TITLE = '选择需要转换的 TXT 文件'
    FILE_DIALOG_TYPES = [
        ('文本文件', '*.txt'),
        ('所有文件', '*.*'),
    ]
    ACTION_LABEL = '打开并选中 MD'

    def __init__(self, parent, dnd_available=False, settings=None):
        # TXT 特有状态 — 必须在 super().__init__ 之前初始化，
        # 因为 _build_ui → _build_extra_options / _restore_extra_settings 会用到
        self.format_mode = tk.IntVar(value=2)
        self.auto_headers = tk.BooleanVar(value=True)
        self._preview_timer = None
        self._preview_request_id: int = 0
        super().__init__(parent, dnd_available=dnd_available, settings=settings)

    # ── 无 COM，不需要超时 ──

    def _use_timeout(self) -> bool:
        return False

    # ── 转换逻辑 ──

    def _convert_one_file(self, f: Path, out_path: Path, **kwargs) -> None:
        from core.txt_converter import convert_file
        convert_file(
            f, out_path,
            mode=kwargs.get('mode', 2),
            auto_headers=kwargs.get('auto_headers', True),
        )

    def _get_extra_worker_kwargs(self) -> dict:
        return {
            'mode': self.format_mode.get(),
            'auto_headers': self.auto_headers.get(),
        }

    # ── 额外设置持久化 ──

    def _restore_extra_settings(self) -> None:
        if self._settings:
            self.format_mode.set(self._settings.get('txt_format_mode', 2))
            self.auto_headers.set(self._settings.get('txt_auto_headers', True))

    def _get_extra_settings(self) -> dict:
        return {
            'txt_format_mode': self.format_mode.get(),
            'txt_auto_headers': self.auto_headers.get(),
        }

    # ── 额外选项行：排版模式 ──

    def _build_extra_options(self, parent) -> None:
        frm_format = ttk.Frame(parent)
        frm_format.pack(fill='x', padx=12, pady=(0, 6))

        ttk.Label(frm_format, text='排版模式：', style='Dim.TLabel').pack(side='left')

        ttk.Radiobutton(
            frm_format, text='直接复制',
            variable=self.format_mode, value=1,
            command=self._schedule_preview,
        ).pack(side='left', padx=4)

        ttk.Radiobutton(
            frm_format, text='保留换行',
            variable=self.format_mode, value=2,
            command=self._schedule_preview,
        ).pack(side='left', padx=4)

        ttk.Radiobutton(
            frm_format, text='合并段内换行',
            variable=self.format_mode, value=3,
            command=self._schedule_preview,
        ).pack(side='left', padx=4)

        ttk.Checkbutton(
            frm_format, text='自动识别章节标题',
            variable=self.auto_headers,
            command=self._schedule_preview,
        ).pack(side='left', padx=(12, 0))

    # ── 中间区域：分栏布局（列表 + 预览） ──

    def _build_middle_area(self, parent) -> None:
        paned = ttk.PanedWindow(parent, orient='horizontal')
        paned.pack(fill='both', expand=True, padx=12, pady=(0, 4))

        # 左侧列表
        frm_list = ttk.Frame(paned)
        paned.add(frm_list, weight=2)
        self._build_listbox(frm_list)

        # 绑定选中事件以触发预览
        self.listbox.bind('<<ListboxSelect>>', self._schedule_preview)

        # 右侧预览
        frm_preview = ttk.Frame(paned)
        paned.add(frm_preview, weight=3)

        self.lbl_preview_title = ttk.Label(
            frm_preview, text='预览 - (请选择文件)', style='Dim.TLabel',
        )
        self.lbl_preview_title.pack(fill='x', pady=(0, 2))

        self.text_preview = tk.Text(
            frm_preview,
            bg=COLORS['bg_card'],
            fg=COLORS['text'],
            insertbackground=COLORS['accent_light'],
            selectbackground=COLORS['accent'],
            selectforeground=COLORS['text_bright'],
            highlightthickness=0,
            borderwidth=0,
            relief='flat',
            font=get_font('size_normal'),
            state='disabled',
            wrap='word',
        )
        self.text_preview.pack(side='left', fill='both', expand=True)

        scrollbar_r = ttk.Scrollbar(
            frm_preview, orient='vertical', command=self.text_preview.yview,
        )
        scrollbar_r.pack(side='right', fill='y')
        self.text_preview.config(yscrollcommand=scrollbar_r.set)

    # ── 预览逻辑 ──

    def _schedule_preview(self, _event=None) -> None:
        if self._preview_timer:
            self.after_cancel(self._preview_timer)
        self._preview_timer = self.after(200, self._update_preview)

    def _update_preview(self) -> None:
        self._preview_request_id += 1
        req_id = self._preview_request_id

        sel = self.listbox.curselection()
        if not sel:
            self.lbl_preview_title.config(text='预览 - (请选择文件)')
            self._set_preview_text('')
            return

        file_path = Path(self.listbox.get(sel[0]))
        if not file_path.is_file():
            self.lbl_preview_title.config(text='预览 - (文件不存在)')
            self._set_preview_text('')
            return

        # 在主线程提取 Tk 变量，避免跨线程访问
        current_mode = self.format_mode.get()
        current_auto_headers = self.auto_headers.get()

        def worker():
            from core.txt_converter import preview_conversion
            try:
                preview, enc = preview_conversion(
                    file_path,
                    mode=current_mode,
                    auto_headers=current_auto_headers,
                )
                def on_done():
                    if req_id == self._preview_request_id:
                        self._apply_preview(file_path.name, enc, preview)
                self.after(0, on_done)
            except Exception as e:
                def on_error():
                    if req_id == self._preview_request_id:
                        self._apply_preview(file_path.name, '未知', f'读取失败：{e}')
                self.after(0, on_error)

        threading.Thread(target=worker, daemon=True).start()

    def _apply_preview(self, filename: str, encoding: str, text: str) -> None:
        self.lbl_preview_title.config(
            text=f'预览 - {filename} (编码: {encoding})',
        )
        self._set_preview_text(text)

    def _set_preview_text(self, text: str) -> None:
        self.text_preview.configure(state='normal')
        self.text_preview.delete('1.0', 'end')
        self.text_preview.insert('1.0', text)
        self.text_preview.configure(state='disabled')

    # ── 清空时额外清理预览 ──

    def _on_clear_extra(self) -> None:
        self._preview_request_id += 1
        self._set_preview_text('')
        self.lbl_preview_title.config(text='预览 - (请选择文件)')

    # ── 新文件添加后自动选中第一个并预览 ──

    def _on_files_added(self) -> None:
        if self.listbox.size() > 0 and not self.listbox.curselection():
            self.listbox.selection_set(0)
            self._schedule_preview()

    # ── 排序时也要刷新预览 ──

    def _on_move_up(self) -> None:
        super()._on_move_up()
        self._schedule_preview()

    def _on_move_down(self) -> None:
        super()._on_move_down()
        self._schedule_preview()

    def _on_delete_key(self, event=None) -> None:
        super()._on_delete_key(event)
        self._schedule_preview()
