#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
FormatConverters Studio v5.0 — 标签页基类

提取 Word / PPT / Excel / TXT 四个标签页的公共逻辑，消除重复代码。
子类只需声明少量类属性并实现 3-4 个抽象/钩子方法即可拥有完整功能。

公共功能包括：
- 工具栏（选择文件、添加文件夹、开始/取消转换、清空、覆盖开关）
- 输出路径设置（源目录 / 自定义目录）
- 完成后动作（打开目录 / 选中文件）
- 文件列表（Listbox + DnD + 右键菜单 + 排序）
- 彩色日志
- 进度条
- 转换工作线程（含取消、覆盖、超时保护）
- 转换完成系统通知
- 用户设置持久化读写
"""

from __future__ import annotations

import os
import time
import threading
from pathlib import Path
from tkinter import ttk, filedialog, messagebox
import tkinter as tk

from ui.theme import COLORS, get_font


class BaseConverterTab(ttk.Frame):
    """所有转换标签页的公共基类。

    子类 **必须** 设置以下类属性::

        ACCEPTED_EXTENSIONS: tuple[str, ...]   # 例如 ('.docx', '.doc')
        OUTPUT_SUFFIX: str                      # 例如 '.pdf'
        SETTINGS_PREFIX: str                    # 例如 'word_'
        FILE_TYPE_LABEL: str                    # 例如 '文件' — 用于日志文本
        CONVERT_VERB: str                       # 例如 '转换' 或 '整理'
        FILE_DIALOG_TITLE: str                  # 例如 '选择需要转换的文件'
        FILE_DIALOG_TYPES: list                 # filedialog filetypes 列表
        ACTION_LABEL: str                       # 例如 '打开并选中 PDF'

    子类 **必须** 实现::

        _convert_one_file(f, out_path, **kwargs) -> None
            在工作线程中执行单个文件的转换。

    子类 **可选** 覆写::

        _create_converter() -> converter_or_None
            返回 COM 转换器实例（带 start/stop），TXT 返回 None。
        _build_extra_options(parent_frame) -> None
            在工具栏下方插入额外选项行（如 TXT 的排版模式）。
        _build_middle_area(parent_frame) -> None
            自定义中间区域布局（如 TXT 的分栏预览）。
        _on_clear_extra() -> None
            清空时的额外操作。
        _on_files_added() -> None
            新文件添加后的额外操作。
        _get_extra_worker_kwargs() -> dict
            传给 _convert_one_file 的额外参数。
        _get_extra_settings() -> dict
            额外需要持久化的设置。
        _restore_extra_settings() -> None
            恢复额外设置。
        _use_timeout() -> bool
            是否启用超时保护（默认 True）。
    """

    # ── 子类必须设置的类属性 ──
    ACCEPTED_EXTENSIONS: tuple[str, ...] = ()
    OUTPUT_SUFFIX: str = '.pdf'
    SETTINGS_PREFIX: str = ''
    FILE_TYPE_LABEL: str = '文件'
    CONVERT_VERB: str = '转换'
    FILE_DIALOG_TITLE: str = '选择文件'
    FILE_DIALOG_TYPES: list = [('所有文件', '*.*')]
    ACTION_LABEL: str = '打开并选中文件'

    def __init__(self, parent: tk.Widget, dnd_available: bool = False, settings=None):
        super().__init__(parent, style='TFrame')
        self._dnd_available = dnd_available
        self._settings = settings

        self.selected_files: list[Path] = []
        self.output_dirs: set[str] = set()
        self.generated_files: list[str] = []

        # 完成后动作：1=仅打开目录；2=打开并选中文件
        self.action_mode = tk.IntVar(value=2)
        # 输出路径模式：1=原文件目录；2=自定义目录
        self.out_dir_mode = tk.IntVar(value=1)
        self.custom_out_dir: str = ""
        # 覆盖已有文件
        self.overwrite_mode = tk.BooleanVar(value=False)
        # 取消信号与转换中状态锁
        self._cancel_event = threading.Event()
        self.is_converting: bool = False
        self._worker_thread: threading.Thread | None = None

        # 从设置中恢复
        pfx = self.SETTINGS_PREFIX
        if self._settings:
            self.action_mode.set(self._settings.get(f'{pfx}action_mode', 2))
            self.out_dir_mode.set(self._settings.get(f'{pfx}out_dir_mode', 1))
            self.custom_out_dir = self._settings.get(f'{pfx}custom_out_dir', '')
            self.overwrite_mode.set(self._settings.get(f'{pfx}overwrite_mode', False))
            self._restore_extra_settings()

        self._build_ui()

    # ──────────────────────────────────────────────────────────
    #  Settings 持久化
    # ──────────────────────────────────────────────────────────

    def save_settings(self) -> None:
        """将当前标签页设置写回 SettingsManager。"""
        if not self._settings:
            return
        pfx = self.SETTINGS_PREFIX
        self._settings.set(f'{pfx}action_mode', self.action_mode.get())
        self._settings.set(f'{pfx}out_dir_mode', self.out_dir_mode.get())
        self._settings.set(f'{pfx}custom_out_dir', self.custom_out_dir)
        self._settings.set(f'{pfx}overwrite_mode', self.overwrite_mode.get())
        # 子类额外设置
        for key, val in self._get_extra_settings().items():
            self._settings.set(key, val)

    def _restore_extra_settings(self) -> None:
        """子类覆写：从 settings 中恢复额外设置。"""
        pass

    def _get_extra_settings(self) -> dict:
        """子类覆写：返回需要额外保存的 {key: value} 字典。"""
        return {}

    # ──────────────────────────────────────────────────────────
    #  UI 构建
    # ──────────────────────────────────────────────────────────

    def _build_ui(self) -> None:
        """构建所有子控件。"""

        # ── 顶部工具栏 ──
        self._frm_toolbar = frm_toolbar = ttk.Frame(self)
        frm_toolbar.pack(fill='x', padx=12, pady=(10, 4))

        self.btn_select = ttk.Button(
            frm_toolbar, text='选择文件', command=self._on_select_files,
        )
        self.btn_select.pack(side='left')

        self.btn_add_folder = ttk.Button(
            frm_toolbar, text='添加文件夹', style='Secondary.TButton',
            command=self._on_add_folder,
        )
        self.btn_add_folder.pack(side='left', padx=4)

        self.btn_convert = ttk.Button(
            frm_toolbar, text=f'开始{self.CONVERT_VERB}',
            command=self._on_start_convert,
            state='disabled',
        )
        self.btn_convert.pack(side='left', padx=2)

        self.btn_cancel = ttk.Button(
            frm_toolbar, text=f'取消{self.CONVERT_VERB}',
            command=self._on_cancel_convert,
            style='Danger.TButton',
        )
        # 初始隐藏取消按钮

        self.btn_clear = ttk.Button(
            frm_toolbar, text='清空列表', command=self._on_clear,
            style='Secondary.TButton', state='disabled',
        )
        self.btn_clear.pack(side='left', padx=(2, 8))

        # 覆盖模式
        ttk.Checkbutton(
            frm_toolbar, text='覆盖已有',
            variable=self.overwrite_mode,
        ).pack(side='left', padx=(0, 8))

        # 完成后动作单选
        sep = ttk.Separator(frm_toolbar, orient='vertical')
        sep.pack(side='left', fill='y', padx=4, pady=2)

        ttk.Radiobutton(
            frm_toolbar, text='仅打开目录',
            variable=self.action_mode, value=1,
        ).pack(side='left', padx=3)

        self.radio_action_file = ttk.Radiobutton(
            frm_toolbar, text=self.ACTION_LABEL,
            variable=self.action_mode, value=2,
        )
        self.radio_action_file.pack(side='left', padx=3)

        # ── 子类额外选项行 ──
        self._build_extra_options(self)

        # ── 输出设置栏 ──
        frm_output = ttk.Frame(self)
        frm_output.pack(fill='x', padx=12, pady=(0, 6))

        ttk.Label(frm_output, text='输出保存：', style='Dim.TLabel').pack(side='left')

        ttk.Radiobutton(
            frm_output, text='源文件目录',
            variable=self.out_dir_mode, value=1,
            command=self._on_out_dir_mode_changed,
        ).pack(side='left', padx=4)

        ttk.Radiobutton(
            frm_output, text='自定义目录',
            variable=self.out_dir_mode, value=2,
            command=self._on_out_dir_mode_changed,
        ).pack(side='left', padx=4)

        self.label_custom_dir = ttk.Label(
            frm_output, text='未选择文件夹', style='Dim.TLabel', width=32, anchor='w',
        )
        self.label_custom_dir.pack(side='left', padx=4)

        self.btn_browse_dir = ttk.Button(
            frm_output, text='浏览...', style='Secondary.TButton',
            command=self._on_browse_out_dir, state='disabled',
        )
        self.btn_browse_dir.pack(side='left', padx=2)

        # 恢复自定义目录显示
        if self.custom_out_dir and self.out_dir_mode.get() == 2:
            self._display_custom_dir(self.custom_out_dir)
            self.btn_browse_dir.config(state='normal')

        # ── 中间区域（默认：文件列表；TXT 子类覆写为分栏布局） ──
        self._build_middle_area(self)

        # ── 状态栏 ──
        self.label_status = ttk.Label(
            self, style='Status.TLabel',
            text=self._make_status_text(0),
        )
        self.label_status.pack(fill='x', padx=12, pady=(0, 4))

        # ── 日志区域 ──
        frm_log = ttk.LabelFrame(self, text='日志')
        frm_log.pack(fill='both', expand=False, padx=12, pady=(0, 6))

        self.text_log = tk.Text(
            frm_log,
            height=8,
            bg=COLORS['bg_input'],
            fg=COLORS['text'],
            insertbackground=COLORS['accent_light'],
            selectbackground=COLORS['accent'],
            selectforeground=COLORS['text_bright'],
            highlightthickness=0,
            borderwidth=0,
            relief='flat',
            font=get_font('size_log'),
            state='disabled',
            wrap='word',
        )
        self.text_log.pack(fill='both', expand=True, padx=2, pady=2)

        # 日志分色标签
        self.text_log.tag_configure('success', foreground='#4caf50')
        self.text_log.tag_configure('error', foreground='#f44336')
        self.text_log.tag_configure('warning', foreground='#ff9800')
        self.text_log.tag_configure('skip', foreground='#8899aa')
        self.text_log.tag_configure('info', foreground=COLORS['text'])
        self.text_log.tag_configure('highlight', foreground='#4da6ff')

        # ── 底部进度区域 ──
        frm_bottom = ttk.Frame(self)
        frm_bottom.pack(fill='x', padx=12, pady=(0, 10))

        self.progress = ttk.Progressbar(
            frm_bottom, orient='horizontal', mode='determinate',
        )
        self.progress.pack(fill='x', pady=(0, 2))

        self.label_progress = ttk.Label(
            frm_bottom, text='', style='Progress.TLabel',
        )
        self.label_progress.pack(fill='x')

    def _build_middle_area(self, parent) -> None:
        """构建中间区域 — 默认为单列文件列表。TXT 子类覆写为分栏。"""
        frm_list = ttk.Frame(parent)
        frm_list.pack(fill='both', expand=True, padx=12, pady=(0, 4))
        self._build_listbox(frm_list)

    def _build_listbox(self, parent) -> None:
        """在 parent 中创建 Listbox + Scrollbar 并注册事件。供子类复用。"""
        self.listbox = tk.Listbox(
            parent,
            selectmode=tk.EXTENDED,
            bg=COLORS['bg_input'],
            fg=COLORS['text'],
            selectbackground=COLORS['accent'],
            selectforeground=COLORS['text_bright'],
            highlightthickness=0,
            borderwidth=0,
            relief='flat',
            font=get_font('size_normal'),
            activestyle='none',
        )
        self.listbox.pack(side='left', fill='both', expand=True)

        scrollbar = ttk.Scrollbar(
            parent, orient='vertical', command=self.listbox.yview,
        )
        scrollbar.pack(side='right', fill='y')
        self.listbox.config(yscrollcommand=scrollbar.set)

        # 绑定事件
        self.listbox.bind('<Delete>', self._on_delete_key)
        self.listbox.bind('<BackSpace>', self._on_delete_key)
        self.listbox.bind('<Double-1>', self._on_double_click)
        self.listbox.bind('<Button-3>', self._on_right_click)

        # 拖放支持
        if self._dnd_available:
            try:
                from tkinterdnd2 import DND_FILES
                self.listbox.drop_target_register(DND_FILES)
                self.listbox.dnd_bind('<<Drop>>', self._on_drop)
            except Exception:
                pass

    def _build_extra_options(self, parent) -> None:
        """子类覆写：在工具栏下方插入额外选项行。"""
        pass

    # ──────────────────────────────────────────────────────────
    #  辅助
    # ──────────────────────────────────────────────────────────

    def _get_out_file_path(self, in_file: Path, out_dir_mode: int | None = None,
                           custom_out_dir: str | None = None) -> Path:
        """获取输出文件路径。若传入显式模式与目录，则优先使用（避免子线程访问 Tk 变量）。"""
        mode = out_dir_mode if out_dir_mode is not None else self.out_dir_mode.get()
        custom_dir = custom_out_dir if custom_out_dir is not None else self.custom_out_dir
        if mode == 2 and custom_dir:
            return Path(custom_dir) / in_file.with_suffix(self.OUTPUT_SUFFIX).name
        return in_file.with_suffix(self.OUTPUT_SUFFIX)

    def _display_custom_dir(self, path_str: str) -> None:
        p = Path(path_str)
        display_name = p.name if p.name else str(p)
        if len(display_name) > 25:
            display_name = display_name[:22] + '...'
        self.label_custom_dir.config(
            text=f'📁 {display_name}', foreground=COLORS['accent_light'],
        )

    def _on_out_dir_mode_changed(self) -> None:
        if self.is_converting:
            return
        if self.out_dir_mode.get() == 2:
            self.btn_browse_dir.config(state='normal')
            if not self.custom_out_dir:
                self._on_browse_out_dir()
        else:
            self.btn_browse_dir.config(state='disabled')

    def _on_browse_out_dir(self) -> None:
        if self.is_converting:
            return
        chosen = filedialog.askdirectory(title='选择统一输出保存文件夹')
        if chosen:
            self.custom_out_dir = chosen
            self._display_custom_dir(chosen)
        elif not self.custom_out_dir:
            self.out_dir_mode.set(1)
            self.btn_browse_dir.config(state='disabled')

    def _make_status_text(self, count: int) -> str:
        dnd = '已启用' if self._dnd_available else '未启用'
        exts = ' / '.join(self.ACCEPTED_EXTENSIONS)
        return f'就绪 | 已选 {count} 个文件 | 拖放: {dnd} | 支持 {exts}'

    def _log(self, msg: str, level: str = 'info') -> None:
        """写入带颜色的日志（线程安全：可从任意线程调用）。"""
        def _do_log():
            self.text_log.configure(state='normal')
            self.text_log.insert('end', msg + '\n', level)
            self.text_log.see('end')
            self.text_log.configure(state='disabled')
        try:
            if threading.current_thread() is threading.main_thread():
                _do_log()
                self.update_idletasks()
            else:
                self.after(0, _do_log)
        except RuntimeError:
            pass  # 窗口已销毁时静默忽略

    # ──────────────────────────────────────────────────────────
    #  文件管理
    # ──────────────────────────────────────────────────────────

    def _add_files(self, paths) -> None:
        current = set(self.listbox.get(0, 'end'))
        added = 0
        for p in paths:
            f = Path(p)
            if f.is_file() and f.suffix.lower() in self.ACCEPTED_EXTENSIONS:
                key = str(f)
                if key not in current:
                    self.selected_files.append(f)
                    self.listbox.insert('end', key)
                    current.add(key)
                    added += 1
        self._update_button_states()
        self.label_status.config(
            text=self._make_status_text(len(self.selected_files)),
        )
        if added:
            self._log(
                f'已添加 {added} 个{self.FILE_TYPE_LABEL}，'
                f'共 {len(self.selected_files)} 个',
                'highlight',
            )
            self._on_files_added()

    def _update_button_states(self) -> None:
        has_files = bool(self.selected_files)
        self.btn_convert.config(state='normal' if has_files else 'disabled')
        self.btn_clear.config(state='normal' if has_files else 'disabled')

    def _on_files_added(self) -> None:
        """子类覆写：文件添加后的额外操作（如 TXT 的自动选中预览）。"""
        pass

    # ──────────────────────────────────────────────────────────
    #  事件处理
    # ──────────────────────────────────────────────────────────

    def _on_select_files(self) -> None:
        if self.is_converting:
            return
        files = filedialog.askopenfilenames(
            title=self.FILE_DIALOG_TITLE,
            filetypes=self.FILE_DIALOG_TYPES,
        )
        if files:
            self._add_files(files)

    def _on_add_folder(self) -> None:
        if self.is_converting:
            return
        folder = filedialog.askdirectory(title='选择文件夹（递归扫描所有子目录）')
        if not folder:
            return
        found: list[str] = []
        try:
            for child in Path(folder).rglob('*'):
                if child.is_file() and child.suffix.lower() in self.ACCEPTED_EXTENSIONS:
                    found.append(str(child))
        except Exception as e:
            self._log(f'扫描文件夹失败：{e}', 'error')
            return
        if found:
            self._add_files(found)
            self._log(f'从文件夹中扫描到 {len(found)} 个文件', 'highlight')
        else:
            self._log('该文件夹下未找到支持的文件类型', 'warning')

    def _on_clear(self) -> None:
        if self.is_converting:
            return
        self.selected_files.clear()
        self.output_dirs.clear()
        self.generated_files.clear()
        self.listbox.delete(0, 'end')
        self.progress['value'] = 0
        self.label_progress.config(text='')
        self._update_button_states()
        self.label_status.config(text=self._make_status_text(0))
        self._on_clear_extra()
        self._log('已清空文件列表')

    def _on_clear_extra(self) -> None:
        """子类覆写：清空时的额外操作（如清空预览面板）。"""
        pass

    def _on_drop(self, event) -> None:
        if self.is_converting:
            return
        try:
            raw_paths = self.tk.splitlist(event.data)
        except Exception:
            raw_paths = [event.data]

        flat_files: list[str] = []
        for p in raw_paths:
            pth = Path(p)
            if pth.is_dir():
                try:
                    for child in pth.rglob('*'):
                        if child.is_file() and child.suffix.lower() in self.ACCEPTED_EXTENSIONS:
                            flat_files.append(str(child))
                except Exception as e:
                    self._log(f'读取目录失败：{pth} → {e}', 'error')
            else:
                flat_files.append(str(pth))
        self._add_files(flat_files)

    def _on_cancel_convert(self) -> None:
        """用户点击取消。"""
        self.btn_cancel.config(state='disabled')
        self._cancel_event.set()
        self._log(f'⚠️ 正在取消{self.CONVERT_VERB}…', 'warning')

    # ──────────────────────────────────────────────────────────
    #  转换工作线程
    # ──────────────────────────────────────────────────────────

    def _create_converter(self):
        """子类覆写：返回 COM 转换器实例（需有 start/stop 方法），或 None。"""
        return None

    def _convert_one_file(self, f: Path, out_path: Path, **kwargs) -> None:
        """子类必须实现：执行单个文件的转换。"""
        raise NotImplementedError

    def _get_extra_worker_kwargs(self) -> dict:
        """子类覆写：返回传给 _convert_one_file 的额外参数。"""
        return {}

    def _use_timeout(self) -> bool:
        """子类覆写：是否对单文件转换启用超时保护。默认 True。"""
        return True

    def _on_start_convert(self) -> None:
        if self.is_converting:
            return
        if not self.selected_files:
            messagebox.showwarning('提示', '请先选择文件。')
            return

        self.is_converting = True

        total = len(self.selected_files)
        self.output_dirs.clear()
        self.generated_files.clear()
        self._cancel_event.clear()
        self.progress['value'] = 0
        self.progress['maximum'] = total

        # 锁定 UI，显示取消按钮
        self.btn_select.config(state='disabled')
        self.btn_add_folder.config(state='disabled')
        self.btn_browse_dir.config(state='disabled')
        self.btn_convert.pack_forget()
        self.btn_cancel.config(state='normal')
        self.btn_cancel.pack(side='left', padx=2, after=self.btn_add_folder)
        self.btn_clear.config(state='disabled')
        self.label_status.config(text=f'正在{self.CONVERT_VERB}中…')

        files_snapshot = list(self.selected_files)
        action = self.action_mode.get()
        do_overwrite = self.overwrite_mode.get()
        out_dir_mode_val = self.out_dir_mode.get()
        custom_out_dir_val = self.custom_out_dir
        extra_kwargs = self._get_extra_worker_kwargs()

        def worker():
            converter = self._create_converter()
            start_time_all = time.perf_counter()
            cancelled = False

            try:
                if converter is not None:
                    converter.start()

                for idx, f in enumerate(files_snapshot, start=1):
                    if self._cancel_event.is_set():
                        # idx 从 1 开始，当前文件尚未执行，跳过数包含当前文件
                        remaining = total - idx + 1
                        self._log(
                            f'⚠️ 用户已取消{self.CONVERT_VERB}，'
                            f'跳过剩余 {remaining} 个文件（含当前）',
                            'warning',
                        )
                        cancelled = True
                        break

                    t0 = time.perf_counter()
                    try:
                        ext = f.suffix.lower()
                        if ext not in self.ACCEPTED_EXTENSIONS:
                            self._log(f'⏭️ 跳过（不支持类型）：{f.name}', 'skip')
                            self._advance_progress(idx, total, f.name, 0)
                            continue

                        out_file = self._get_out_file_path(
                            f, out_dir_mode=out_dir_mode_val, custom_out_dir=custom_out_dir_val,
                        )
                        out_file.parent.mkdir(parents=True, exist_ok=True)

                        if out_file.exists():
                            if do_overwrite:
                                try:
                                    if out_file.is_dir():
                                        import shutil
                                        shutil.rmtree(out_file)
                                    else:
                                        out_file.unlink()
                                    self._log(f'已删除旧文件：{out_file.name}', 'skip')
                                except Exception as e:
                                    self._log(
                                        f'❌ 无法删除已有文件：{out_file.name} → {e}',
                                        'error',
                                    )
                                    self._advance_progress(idx, total, f.name, 0)
                                    continue
                            else:
                                self._log(f'⏭️ 跳过（已存在）：{out_file.name}', 'skip')
                                self._advance_progress(idx, total, f.name, 0)
                                continue

                        self._log(f'正在{self.CONVERT_VERB}：{f.name}')

                        # 直接在当前工作线程中顺序执行（遵守 COM STA 线程模型，避免 RPC_E_WRONG_THREAD）
                        self._convert_one_file(
                            f, out_file, converter=converter, **extra_kwargs,
                        )

                        elapsed = time.perf_counter() - t0

                        if out_file.exists():
                            self._log(
                                f'✅ 完成：{out_file.name}（{elapsed:.1f}s）',
                                'success',
                            )
                            self.output_dirs.add(str(out_file.parent))
                            self.generated_files.append(str(out_file))
                        else:
                            self._log(
                                f'❌ 失败（未生成输出文件）：{f.name}',
                                'error',
                            )
                    except InterruptedError:
                        self._log(
                            f'⚠️ 用户已取消{self.CONVERT_VERB}：{f.name}',
                            'warning',
                        )
                        cancelled = True
                        break
                    except Exception as e:
                        if self._cancel_event.is_set():
                            self._log(
                                f'⚠️ 用户已取消{self.CONVERT_VERB}：{f.name}',
                                'warning',
                            )
                            cancelled = True
                            break
                        elapsed = time.perf_counter() - t0
                        self._log(
                            f'❌ 失败：{f.name} → {e}（{elapsed:.1f}s）',
                            'error',
                        )
                    finally:
                        elapsed = time.perf_counter() - t0
                        self._advance_progress(idx, total, f.name, elapsed)
            finally:
                if converter is not None:
                    converter.stop()

            total_elapsed = time.perf_counter() - start_time_all
            self.after(0, lambda: self._on_convert_done(
                action, total_elapsed, cancelled,
            ))

        self._worker_thread = threading.Thread(target=worker, daemon=True)
        self._worker_thread.start()

    def wait_until_stopped(self, timeout: float = 3.0) -> bool:
        """等待工作线程退出并释放 COM 转换器。"""
        if self._worker_thread and self._worker_thread.is_alive():
            self._worker_thread.join(timeout=timeout)
            return not self._worker_thread.is_alive()
        return True

    def _advance_progress(self, idx: int, total: int, name: str,
                          elapsed: float) -> None:
        """更新进度条（线程安全：可从任意线程调用）。"""
        elapsed_str = f'（{elapsed:.1f}s）' if elapsed > 0 else ''
        def _do():
            self.progress['value'] = idx
            self.label_progress.config(
                text=f'处理 {idx}/{total}: {name} {elapsed_str}',
            )
        try:
            if threading.current_thread() is threading.main_thread():
                _do()
                self.update_idletasks()
            else:
                self.after(0, _do)
        except RuntimeError:
            pass

    def _on_convert_done(self, action: int, total_elapsed: float,
                         cancelled: bool = False) -> None:
        self.is_converting = False
        ok_count = len(self.generated_files)
        total = len(self.selected_files)
        avg_str = (
            f'，平均 {total_elapsed / ok_count:.1f}s/个'
            if ok_count > 0 else ''
        )

        if cancelled:
            status_msg = (
                f'{self.CONVERT_VERB}已取消 — '
                f'成功 {ok_count}/{total} | '
                f'耗时 {total_elapsed:.1f}s{avg_str}'
            )
            self.label_progress.config(text='已取消')
            self._log(f'⚠️ {status_msg}', 'warning')
        else:
            status_msg = (
                f'{self.CONVERT_VERB}完成 — '
                f'成功 {ok_count}/{total} | '
                f'总耗时 {total_elapsed:.1f}s{avg_str}'
            )
            self.label_progress.config(text='全部完成')
            self._log(f'🎉 {status_msg}', 'success')

        self.label_status.config(text=status_msg)

        # 恢复 UI
        self.btn_cancel.pack_forget()
        self.btn_convert.pack(side='left', padx=2, after=self.btn_add_folder)
        self.btn_select.config(state='normal')
        self.btn_add_folder.config(state='normal')
        if self.out_dir_mode.get() == 2:
            self.btn_browse_dir.config(state='normal')
        self._update_button_states()
        self._cancel_event.clear()

        # 系统通知
        try:
            root = self.winfo_toplevel()
            root.bell()
            if root.state() == 'iconic' or not root.focus_get():
                root.wm_attributes('-topmost', True)
                root.after(3000, lambda: root.wm_attributes('-topmost', False))
        except Exception:
            pass

        if not cancelled:
            if action == 1:
                self._open_output_dirs()
            elif action == 2:
                self._select_generated_files()

    def _open_output_dirs(self) -> None:
        from core.explorer_utils import open_directories
        dirs = self.output_dirs if self.output_dirs else {
            str(self._get_out_file_path(f).parent) for f in self.selected_files
        }
        if not dirs:
            self._log('没有可打开的目录')
            return
        fallback = list(self.selected_files)
        threading.Thread(
            target=lambda: open_directories(dirs, fallback_files=fallback, log_cb=self._log),
            daemon=True,
        ).start()

    def _select_generated_files(self) -> None:
        from core.explorer_utils import select_files_in_explorer
        if not self.generated_files:
            self._log('本次未生成新文件')
            return
        gen_files = list(self.generated_files)
        threading.Thread(
            target=lambda: select_files_in_explorer(gen_files, log_cb=self._log),
            daemon=True,
        ).start()

    # ──────────────────────────────────────────────────────────
    #  列表排序（上移/下移）
    # ──────────────────────────────────────────────────────────

    def _on_move_up(self) -> None:
        if self.is_converting:
            return
        sel = self.listbox.curselection()
        if not sel or sel[0] == 0:
            return
        idx = sel[0]
        text_above = self.listbox.get(idx - 1)
        text_cur = self.listbox.get(idx)
        self.listbox.delete(idx - 1, idx)
        self.listbox.insert(idx - 1, text_cur)
        self.listbox.insert(idx, text_above)
        self.selected_files[idx - 1], self.selected_files[idx] = \
            self.selected_files[idx], self.selected_files[idx - 1]
        self.listbox.selection_set(idx - 1)

    def _on_move_down(self) -> None:
        if self.is_converting:
            return
        sel = self.listbox.curselection()
        if not sel or sel[-1] >= self.listbox.size() - 1:
            return
        idx = sel[-1]
        text_cur = self.listbox.get(idx)
        text_below = self.listbox.get(idx + 1)
        self.listbox.delete(idx, idx + 1)
        self.listbox.insert(idx, text_below)
        self.listbox.insert(idx + 1, text_cur)
        self.selected_files[idx], self.selected_files[idx + 1] = \
            self.selected_files[idx + 1], self.selected_files[idx]
        self.listbox.selection_set(idx + 1)

    # ──────────────────────────────────────────────────────────
    #  右键菜单与快捷键事件
    # ──────────────────────────────────────────────────────────

    def _on_delete_key(self, _event=None) -> None:
        if self.is_converting:
            return
        selected_indices = self.listbox.curselection()
        if not selected_indices:
            return

        removed = 0
        for idx in sorted(selected_indices, reverse=True):
            file_path = Path(self.listbox.get(idx))
            if file_path in self.selected_files:
                self.selected_files.remove(file_path)
            out_str = str(self._get_out_file_path(file_path))
            if out_str in self.generated_files:
                self.generated_files.remove(out_str)
            self.listbox.delete(idx)
            removed += 1

        self._update_button_states()
        self.label_status.config(
            text=self._make_status_text(len(self.selected_files)),
        )
        self._log(f'已从列表中移除 {removed} 个文件')

    def _on_double_click(self, _event=None) -> None:
        if self.is_converting:
            return
        selected_indices = self.listbox.curselection()
        if not selected_indices:
            return
        idx = selected_indices[-1]
        file_path = Path(self.listbox.get(idx))

        out_file = self._get_out_file_path(file_path)
        target_path = out_file if out_file.exists() else file_path

        if target_path.exists():
            try:
                os.startfile(str(target_path))
                self._log(f'已打开：{target_path.name}', 'highlight')
            except Exception as e:
                self._log(f'打开文件失败：{target_path.name} -> {e}', 'error')
        else:
            self._log(f'文件不存在：{target_path}', 'warning')

    def _on_locate_in_explorer(self) -> None:
        if self.is_converting:
            return
        selected_indices = self.listbox.curselection()
        if not selected_indices:
            return
        idx = selected_indices[-1]
        file_path = Path(self.listbox.get(idx))

        if file_path.is_file():
            import subprocess
            try:
                subprocess.Popen(["explorer", f"/select,{file_path}"])
                self._log(f'已在资源管理器中定位：{file_path.name}', 'highlight')
            except Exception as e:
                self._log(f'定位失败：{file_path.name} -> {e}', 'error')

    def _on_right_click(self, event) -> None:
        if self.is_converting:
            return
        clicked_idx = self.listbox.nearest(event.y)
        bbox = self.listbox.bbox(clicked_idx)
        if bbox and (bbox[1] <= event.y <= bbox[1] + bbox[3]):
            cur_sel = self.listbox.curselection()
            if clicked_idx not in cur_sel:
                self.listbox.selection_clear(0, 'end')
                self.listbox.selection_set(clicked_idx)
                self.listbox.activate(clicked_idx)

        menu = tk.Menu(
            self, tearoff=0,
            bg=COLORS['bg_card'], fg=COLORS['text'],
            activebackground=COLORS['accent'],
            activeforeground=COLORS['text_bright'],
        )

        has_selection = bool(self.listbox.curselection())

        if has_selection:
            menu.add_command(
                label="打开/查看文件 (双击)", command=self._on_double_click,
            )
            menu.add_command(
                label="在资源管理器中定位", command=self._on_locate_in_explorer,
            )
            menu.add_separator()
            sel = self.listbox.curselection()
            can_up = sel and sel[0] > 0
            can_down = sel and sel[-1] < self.listbox.size() - 1
            menu.add_command(
                label="上移 ↑", command=self._on_move_up,
                state='normal' if can_up else 'disabled',
            )
            menu.add_command(
                label="下移 ↓", command=self._on_move_down,
                state='normal' if can_down else 'disabled',
            )
            menu.add_separator()
            menu.add_command(
                label="删除所选文件 (Delete)", command=self._on_delete_key,
            )

        menu.add_command(
            label="清空列表", command=self._on_clear,
            state='normal' if self.selected_files else 'disabled',
        )

        try:
            menu.tk_popup(event.x_root, event.y_root)
        finally:
            menu.grab_release()
