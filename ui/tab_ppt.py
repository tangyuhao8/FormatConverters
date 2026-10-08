#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
FormatConverters Studio v5.0 — PPT 转换标签页

继承 BaseConverterTab，支持：
1. PPT 批量转 PDF（原有核心功能）
2. PPT 批量制作 4K 图片版 PPT（逐页导出 4K PNG + 生成无失真 PicturePPT.pptx）
3. PPT 批量导出 4K 逐页高清图片（PNG 序列）
"""

from __future__ import annotations

import re
from pathlib import Path
from tkinter import ttk
import tkinter as tk

from ui.base_tab import BaseConverterTab


class PPTTab(BaseConverterTab):
    """PowerPoint 批量转换标签页（支持 PPT 转 PDF、4K 图片版 PPT、4K 逐页图片）。"""

    ACCEPTED_EXTENSIONS = ('.ppt', '.pptx', '.pptm')
    OUTPUT_SUFFIX = '.pdf'
    SETTINGS_PREFIX = 'ppt_'
    FILE_TYPE_LABEL = 'PPT 文件'
    CONVERT_VERB = '转换'
    FILE_DIALOG_TITLE = '选择需要转换的 PPT 文件'
    FILE_DIALOG_TYPES = [
        ('PowerPoint 演示文稿', '*.pptx *.ppt *.pptm'),
        ('所有文件', '*.*'),
    ]
    ACTION_LABEL = '打开并选中输出'

    def __init__(self, parent, dnd_available=False, settings=None):
        # PPT 特有状态 — 必须在 super().__init__ 之前初始化，
        # 因为 _build_ui → _build_extra_options / _restore_extra_settings 会用到
        self.convert_mode = tk.IntVar(value=1)
        self.pixel_width_var = tk.StringVar(value='4000 (超清推荐)')
        self.keep_png_var = tk.BooleanVar(value=True)
        super().__init__(parent, dnd_available=dnd_available, settings=settings)

    def _create_converter(self):
        from core.ppt_converter import PPTCOMConverter
        return PPTCOMConverter(log_cb=lambda msg: self._log(msg))

    def _build_extra_options(self, parent) -> None:
        """构建工具栏下方的模式选择与 4K 参数行。"""
        frm_extra = ttk.Frame(parent)
        frm_extra.pack(fill='x', padx=12, pady=(0, 6))

        # ── 转换模式单选 ──
        ttk.Label(frm_extra, text='转换模式：', style='Dim.TLabel').pack(side='left')

        ttk.Radiobutton(
            frm_extra, text='PPT 转 PDF',
            variable=self.convert_mode, value=1,
            command=self._on_mode_changed,
        ).pack(side='left', padx=4)

        ttk.Radiobutton(
            frm_extra, text='4K 图片版 PPT (.pptx)',
            variable=self.convert_mode, value=2,
            command=self._on_mode_changed,
        ).pack(side='left', padx=4)

        ttk.Radiobutton(
            frm_extra, text='4K 逐页图片 (PNG)',
            variable=self.convert_mode, value=3,
            command=self._on_mode_changed,
        ).pack(side='left', padx=4)

        # 分隔线
        sep = ttk.Separator(frm_extra, orient='vertical')
        sep.pack(side='left', fill='y', padx=8, pady=2)

        # ── 4K 参数设置 ──
        self.lbl_width = ttk.Label(frm_extra, text='渲染宽度：', style='Dim.TLabel')
        self.lbl_width.pack(side='left', padx=(2, 2))

        self.cbo_width = ttk.Combobox(
            frm_extra,
            textvariable=self.pixel_width_var,
            values=[
                '4000 (超清推荐)',
                '3840 (4K UHD)',
                '7680 (8K 极清)',
                '2560 (2K QHD)',
                '1920 (1080P)',
            ],
            width=15,
        )
        self.cbo_width.pack(side='left', padx=2)

        self.chk_keep_png = ttk.Checkbutton(
            frm_extra,
            text='保留 PNG 目录',
            variable=self.keep_png_var,
        )
        self.chk_keep_png.pack(side='left', padx=(8, 4))

        # 同步初始控件状态
        self._on_mode_changed()

    def _on_mode_changed(self) -> None:
        """当用户切换 PPT 转换模式时，切换对应控件的可用状态与提示文案。"""
        mode = self.convert_mode.get()
        if mode == 1:
            # 转为 PDF
            self.lbl_width.config(state='disabled')
            self.cbo_width.config(state='disabled')
            self.chk_keep_png.config(state='disabled')
            if hasattr(self, 'radio_action_file'):
                self.radio_action_file.config(text='打开并选中 PDF')
        elif mode == 2:
            # 4K 图片版 PPT
            self.lbl_width.config(state='normal')
            self.cbo_width.config(state='normal')
            self.chk_keep_png.config(state='normal')
            if hasattr(self, 'radio_action_file'):
                self.radio_action_file.config(text='打开并选中 PPTX')
        elif mode == 3:
            # 4K 逐页图片 (PNG)
            self.lbl_width.config(state='normal')
            self.cbo_width.config(state='normal')
            self.chk_keep_png.config(state='disabled')
            if hasattr(self, 'radio_action_file'):
                self.radio_action_file.config(text='打开并选中图片')

    def _get_out_file_path(self, in_file: Path, out_dir_mode: int | None = None,
                           custom_out_dir: str | None = None) -> Path:
        """根据当前转换模式计算预期输出的目标文件或目标文件夹路径。"""
        mode = out_dir_mode if out_dir_mode is not None else self.out_dir_mode.get()
        custom_dir = custom_out_dir if custom_out_dir is not None else self.custom_out_dir
        base_dir = Path(custom_dir) if (mode == 2 and custom_dir) else in_file.parent

        c_mode = self.convert_mode.get()
        if c_mode == 1:
            return base_dir / in_file.with_suffix('.pdf').name
        elif c_mode == 2:
            # 独立子文件夹存放图片版 PPTX 与对应的 PNG 序列
            return base_dir / f"{in_file.stem}_PicturePPT" / f"{in_file.stem}_PicturePPT.pptx"
        elif c_mode == 3:
            # 存放导出高清图片的专属文件夹
            return base_dir / f"{in_file.stem}_4K_Images"
        return base_dir / in_file.with_suffix('.pdf').name

    def _get_extra_worker_kwargs(self) -> dict:
        """提取供工作线程转换单文件所需的参数。"""
        val = self.pixel_width_var.get()
        m = re.search(r'\d+', val)
        width = int(m.group(0)) if m else 4000
        if not (640 <= width <= 8192):
            width = 4000

        return {
            'convert_mode': self.convert_mode.get(),
            'pixel_width': width,
            'keep_png': self.keep_png_var.get(),
            'cancel_event': self._cancel_event,
        }

    def _convert_one_file(self, f: Path, out_path: Path, **kwargs) -> None:
        """执行单个 PPT 文件的转换逻辑。"""
        converter = kwargs['converter']
        c_mode = kwargs.get('convert_mode', 1)
        pixel_width = kwargs.get('pixel_width', 4000)
        keep_png = kwargs.get('keep_png', True)
        cancel_event = kwargs.get('cancel_event', None)

        if c_mode == 1:
            converter.convert_one(f, out_path)
        elif c_mode == 2:
            converter.convert_to_4k_picture_ppt(
                f,
                out_dir=out_path.parent,
                pixel_width=pixel_width,
                keep_png=keep_png,
                cancel_event=cancel_event,
            )
        elif c_mode == 3:
            converter.export_4k_images(
                f,
                out_dir=out_path,
                pixel_width=pixel_width,
                cancel_event=cancel_event,
            )

    def _restore_extra_settings(self) -> None:
        """从持久化设置恢复 PPT 额外设置。"""
        if self._settings:
            self.convert_mode.set(self._settings.get('ppt_convert_mode', 1))
            self.pixel_width_var.set(str(self._settings.get('ppt_4k_width', '4000 (超清推荐)')))
            self.keep_png_var.set(self._settings.get('ppt_keep_png', True))

    def _get_extra_settings(self) -> dict:
        """返回需要持久化保存的额外配置项。"""
        return {
            'ppt_convert_mode': self.convert_mode.get(),
            'ppt_4k_width': self.pixel_width_var.get(),
            'ppt_keep_png': self.keep_png_var.get(),
        }
