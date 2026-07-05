#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
FormatConverters Studio v5.0 — Word 转 PDF 标签页

继承 BaseConverterTab，仅声明 Word 特定的扩展名、对话框和转换逻辑。
"""

from __future__ import annotations

from pathlib import Path

from ui.base_tab import BaseConverterTab


class WordTab(BaseConverterTab):
    """Word / 文本 → PDF 批量转换标签页。"""

    ACCEPTED_EXTENSIONS = ('.docx', '.doc', '.txt')
    OUTPUT_SUFFIX = '.pdf'
    SETTINGS_PREFIX = 'word_'
    FILE_TYPE_LABEL = '文件'
    CONVERT_VERB = '转换'
    FILE_DIALOG_TITLE = '选择需要转换的文件'
    FILE_DIALOG_TYPES = [
        ('Word 和文本文件', '*.docx *.doc *.txt'),
        ('Word 文档', '*.docx *.doc'),
        ('文本文件', '*.txt'),
        ('所有文件', '*.*'),
    ]
    ACTION_LABEL = '打开并选中 PDF'

    def _create_converter(self):
        from core.word_converter import WordCOMConverter
        return WordCOMConverter(log_cb=lambda msg: self._log(msg))

    def _convert_one_file(self, f: Path, out_path: Path, **kwargs) -> None:
        converter = kwargs['converter']
        converter.convert_one(f, out_path)
