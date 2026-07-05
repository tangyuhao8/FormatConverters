#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
FormatConverters Studio v5.0 — PPT 转 PDF 标签页

继承 BaseConverterTab，仅声明 PPT 特定的扩展名、对话框和转换逻辑。
"""

from __future__ import annotations

from pathlib import Path

from ui.base_tab import BaseConverterTab


class PPTTab(BaseConverterTab):
    """PowerPoint → PDF 批量转换标签页。"""

    ACCEPTED_EXTENSIONS = ('.ppt', '.pptx')
    OUTPUT_SUFFIX = '.pdf'
    SETTINGS_PREFIX = 'ppt_'
    FILE_TYPE_LABEL = 'PPT 文件'
    CONVERT_VERB = '转换'
    FILE_DIALOG_TITLE = '选择需要转换的 PPT 文件'
    FILE_DIALOG_TYPES = [
        ('PowerPoint 演示文稿', '*.pptx *.ppt'),
        ('所有文件', '*.*'),
    ]
    ACTION_LABEL = '打开并选中 PDF'

    def _create_converter(self):
        from core.ppt_converter import PPTCOMConverter
        return PPTCOMConverter(log_cb=lambda msg: self._log(msg))

    def _convert_one_file(self, f: Path, out_path: Path, **kwargs) -> None:
        converter = kwargs['converter']
        converter.convert_one(f, out_path)
