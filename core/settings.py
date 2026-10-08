#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
FormatConverters Studio — 用户设置持久化管理器

基于 JSON 文件存储用户偏好设置，支持窗口几何、各标签页参数、
覆盖模式等设置项的自动保存与恢复。

存储位置：~/.format_converters_studio.json
"""

from __future__ import annotations

import os
import json
from pathlib import Path
from typing import Any, Dict, Optional


# 默认设置文件路径
_SETTINGS_FILE = Path.home() / '.format_converters_studio.json'

# 默认设置模板
_DEFAULTS: Dict[str, Any] = {
    # 窗口几何
    'geometry': '',  # 空字符串表示使用代码中的默认值

    # Word 标签页
    'word_action_mode': 2,
    'word_out_dir_mode': 1,
    'word_custom_out_dir': '',
    'word_overwrite_mode': False,

    # PPT 标签页
    'ppt_action_mode': 2,
    'ppt_out_dir_mode': 1,
    'ppt_custom_out_dir': '',
    'ppt_overwrite_mode': False,
    'ppt_convert_mode': 1,
    'ppt_4k_width': '4000 (超清推荐)',
    'ppt_keep_png': True,

    # Excel 标签页
    'excel_action_mode': 2,
    'excel_out_dir_mode': 1,
    'excel_custom_out_dir': '',
    'excel_overwrite_mode': False,

    # TXT 标签页
    'txt_action_mode': 2,
    'txt_out_dir_mode': 1,
    'txt_custom_out_dir': '',
    'txt_overwrite_mode': False,
    'txt_format_mode': 2,
    'txt_auto_headers': True,
}


class SettingsManager:
    """用户设置持久化管理器。

    用法示例::

        settings = SettingsManager()
        settings.load()

        # 读取
        mode = settings.get('word_action_mode', 2)

        # 写入
        settings.set('word_action_mode', 1)
        settings.save()
    """

    def __init__(self, path: Optional[Path] = None):
        """初始化设置管理器。

        Args:
            path: 设置文件路径。默认为 ``~/.format_converters_studio.json``。
        """
        self._path = path or _SETTINGS_FILE
        self._data: Dict[str, Any] = dict(_DEFAULTS)

    def load(self) -> None:
        """从磁盘加载设置。文件不存在或解析失败时使用默认值。"""
        if not self._path.is_file():
            return
        try:
            with open(self._path, 'r', encoding='utf-8') as f:
                stored = json.load(f)
            if isinstance(stored, dict):
                # 合并：只覆盖已知的键（忽略陈旧/未知键）
                for key in _DEFAULTS:
                    if key in stored:
                        self._data[key] = stored[key]
        except Exception:
            pass  # 文件损坏时静默回退到默认值

    def save(self) -> None:
        """将当前设置原子化持久化到磁盘。"""
        tmp_path = None
        try:
            self._path.parent.mkdir(parents=True, exist_ok=True)
            tmp_path = self._path.with_name(self._path.name + '.tmp')
            with open(tmp_path, 'w', encoding='utf-8') as f:
                json.dump(self._data, f, ensure_ascii=False, indent=2)
            os.replace(tmp_path, self._path)
        except Exception:
            if tmp_path is not None and tmp_path.exists():
                try:
                    tmp_path.unlink()
                except Exception:
                    pass

    def get(self, key: str, default: Any = None) -> Any:
        """获取设置项的值。

        Args:
            key: 设置键名。
            default: 键不存在时的默认值。

        Returns:
            设置项的值。
        """
        return self._data.get(key, default)

    def set(self, key: str, value: Any) -> None:
        """设置一个配置项。

        Args:
            key: 设置键名。
            value: 设置值。
        """
        self._data[key] = value

    def get_all(self) -> Dict[str, Any]:
        """返回所有设置项的副本。"""
        return dict(self._data)
