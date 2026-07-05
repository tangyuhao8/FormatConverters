#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
FormatConverters Studio v5.0 — Excel 转 PDF 标签页

继承 BaseConverterTab，仅声明 Excel 特定的扩展名、对话框和转换逻辑。
"""

from __future__ import annotations

from pathlib import Path

from ui.base_tab import BaseConverterTab


class ExcelTab(BaseConverterTab):
    """Excel → PDF 批量转换标签页。"""

    ACCEPTED_EXTENSIONS = ('.xlsx', '.xls')
    OUTPUT_SUFFIX = '.pdf'
    SETTINGS_PREFIX = 'excel_'
    FILE_TYPE_LABEL = 'Excel 文件'
    CONVERT_VERB = '转换'
    FILE_DIALOG_TITLE = '选择需要转换的 Excel 文件'
    FILE_DIALOG_TYPES = [
        ('Excel 工作簿', '*.xlsx *.xls'),
        ('所有文件', '*.*'),
    ]
    ACTION_LABEL = '打开并选中 PDF'

    def _create_converter(self):
        from core.excel_converter import ExcelCOMConverter
        return ExcelCOMConverter(log_cb=lambda msg: self._log(msg))

    def _convert_one_file(self, f: Path, out_path: Path, **kwargs) -> None:
        converter = kwargs['converter']
        converter.convert_one(f, out_path)
