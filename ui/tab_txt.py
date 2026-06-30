#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
FormatConverters Studio v4.0 — TXT 转 Markdown 整理标签页

支持将 .txt 文件转换为结构化的 Markdown，提供三种排版模式，
并带有实时预览面板。

v4.0 新增：
- 转换中取消按钮
- 覆盖已有文件开关
- 日志分色渲染
- 添加文件夹按钮
- 列表排序上移/下移
- 转换完成系统通知
- 用户设置持久化集成
"""

from __future__ import annotations

import os
import time
import threading
from pathlib import Path
from tkinter import ttk, filedialog, messagebox
import tkinter as tk

from ui.theme import COLORS, FONTS, get_font

# 支持的文件扩展名
ACCEPTED_EXTENSIONS = ('.txt',)


class TxtTab(ttk.Frame):
    """TXT 转换与整理标签页。"""

    def __init__(self, parent: tk.Widget, dnd_available: bool = False, settings=None):
        super().__init__(parent, style='TFrame')
        self._dnd_available = dnd_available
        self._settings = settings

        self.selected_files: list[Path] = []
        self.output_dirs: set[str] = set()
        self.generated_mds: list[str] = []

        # 格式化模式：1=直接复制, 2=保留换行, 3=合并段内换行
        self.format_mode = tk.IntVar(value=2)
        # 自动识别章节
        self.auto_headers = tk.BooleanVar(value=True)

        # 完成后动作
        self.action_mode = tk.IntVar(value=2)
        # 输出路径模式
        self.out_dir_mode = tk.IntVar(value=1)
        self.custom_out_dir: str = ""
        # 覆盖已有文件
        self.overwrite_mode = tk.BooleanVar(value=False)
        # 取消信号
        self._cancel_event = threading.Event()

        # 节流预览定时器
        self._preview_timer = None

        if self._settings:
            self.action_mode.set(self._settings.get('txt_action_mode', 2))
            self.out_dir_mode.set(self._settings.get('txt_out_dir_mode', 1))
            self.custom_out_dir = self._settings.get('txt_custom_out_dir', '')
            self.format_mode.set(self._settings.get('txt_format_mode', 2))
            self.auto_headers.set(self._settings.get('txt_auto_headers', True))
            self.overwrite_mode.set(self._settings.get('txt_overwrite_mode', False))

        self._build_ui()

    def save_settings(self) -> None:
        """将当前标签页设置写回 SettingsManager。"""
        if not self._settings:
            return
        self._settings.set('txt_action_mode', self.action_mode.get())
        self._settings.set('txt_out_dir_mode', self.out_dir_mode.get())
        self._settings.set('txt_custom_out_dir', self.custom_out_dir)
        self._settings.set('txt_format_mode', self.format_mode.get())
        self._settings.set('txt_auto_headers', self.auto_headers.get())
        self._settings.set('txt_overwrite_mode', self.overwrite_mode.get())

    # ──────────────────────────────────────────────────────────
    #  UI 构建
    # ──────────────────────────────────────────────────────────

    def _build_ui(self) -> None:
        """构建所有子控件。"""

        # ── 顶部工具栏 ──
        frm_toolbar = ttk.Frame(self)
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
            frm_toolbar, text='开始整理', command=self._on_start_convert,
            state='disabled',
        )
        self.btn_convert.pack(side='left', padx=2)

        self.btn_cancel = ttk.Button(
            frm_toolbar, text='取消转换', command=self._on_cancel_convert,
            style='Danger.TButton',
        )
        # 初始隐藏取消按钮

        self.btn_clear = ttk.Button(
            frm_toolbar, text='清空列表', command=self._on_clear,
            style='Secondary.TButton', state='disabled',
        )
        self.btn_clear.pack(side='left', padx=(2, 8))

        # 完成后动作单选
        sep = ttk.Separator(frm_toolbar, orient='vertical')
        sep.pack(side='left', fill='y', padx=4, pady=2)

        ttk.Radiobutton(
            frm_toolbar, text='仅打开目录',
            variable=self.action_mode, value=1,
        ).pack(side='left', padx=3)

        ttk.Radiobutton(
            frm_toolbar, text='打开并选中 MD',
            variable=self.action_mode, value=2,
        ).pack(side='left', padx=3)

        # ── 格式化设置栏 ──
        frm_format = ttk.Frame(self)
        frm_format.pack(fill='x', padx=12, pady=(0, 6))

        ttk.Label(frm_format, text='排版模式：', style='Dim.TLabel').pack(side='left')

        ttk.Radiobutton(
            frm_format, text='直接复制',
            variable=self.format_mode, value=1, command=self._schedule_preview,
        ).pack(side='left', padx=4)

        ttk.Radiobutton(
            frm_format, text='保留换行',
            variable=self.format_mode, value=2, command=self._schedule_preview,
        ).pack(side='left', padx=4)

        ttk.Radiobutton(
            frm_format, text='合并段内换行',
            variable=self.format_mode, value=3, command=self._schedule_preview,
        ).pack(side='left', padx=4)

        ttk.Checkbutton(
            frm_format, text='自动识别章节标题',
            variable=self.auto_headers, command=self._schedule_preview,
        ).pack(side='left', padx=(12, 0))

        # ── 输出设置栏 ──
        frm_output = ttk.Frame(self)
        frm_output.pack(fill='x', padx=12, pady=(0, 6))

        ttk.Label(frm_output, text='输出保存：', style='Dim.TLabel').pack(side='left')

        ttk.Radiobutton(
            frm_output, text='源文件目录',
            variable=self.out_dir_mode, value=1, command=self._on_out_dir_mode_changed,
        ).pack(side='left', padx=4)

        ttk.Radiobutton(
            frm_output, text='自定义目录',
            variable=self.out_dir_mode, value=2, command=self._on_out_dir_mode_changed,
        ).pack(side='left', padx=4)

        self.label_custom_dir = ttk.Label(
            frm_output, text='未选择文件夹', style='Dim.TLabel', width=20, anchor='w'
        )
        self.label_custom_dir.pack(side='left', padx=4)

        self.btn_browse_dir = ttk.Button(
            frm_output, text='浏览...', style='Secondary.TButton',
            command=self._on_browse_out_dir, state='disabled',
        )
        self.btn_browse_dir.pack(side='left', padx=2)

        # 覆盖模式
        ttk.Checkbutton(
            frm_output, text='覆盖已有',
            variable=self.overwrite_mode,
        ).pack(side='left', padx=(12, 0))

        if self.custom_out_dir and self.out_dir_mode.get() == 2:
            p = Path(self.custom_out_dir)
            display_name = p.name if p.name else str(p)
            if len(display_name) > 15:
                display_name = display_name[:12] + '...'
            self.label_custom_dir.config(text=f'📁 {display_name}', foreground=COLORS['accent_light'])
            self.btn_browse_dir.config(state='normal')

        # ── 中间区域：左右分割（列表 + 预览） ──
        paned = ttk.PanedWindow(self, orient='horizontal')
        paned.pack(fill='both', expand=True, padx=12, pady=(0, 4))

        # 左侧列表
        frm_list = ttk.Frame(paned)
        paned.add(frm_list, weight=2)

        self.listbox = tk.Listbox(
            frm_list,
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

        scrollbar_l = ttk.Scrollbar(
            frm_list, orient='vertical', command=self.listbox.yview,
        )
        scrollbar_l.pack(side='right', fill='y')
        self.listbox.config(yscrollcommand=scrollbar_l.set)

        self.listbox.bind('<Delete>', self._on_delete_key)
        self.listbox.bind('<BackSpace>', self._on_delete_key)
        self.listbox.bind('<Double-1>', self._on_double_click)
        self.listbox.bind('<Button-3>', self._on_right_click)
        self.listbox.bind('<<ListboxSelect>>', self._schedule_preview)

        if self._dnd_available:
            try:
                from tkinterdnd2 import DND_FILES
                self.listbox.drop_target_register(DND_FILES)
                self.listbox.dnd_bind('<<Drop>>', self._on_drop)
            except Exception:
                pass

        # 右侧预览
        frm_preview = ttk.Frame(paned)
        paned.add(frm_preview, weight=3)

        self.lbl_preview_title = ttk.Label(
            frm_preview, text='预览 - (请选择文件)', style='Dim.TLabel'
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
            height=6,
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

    # ──────────────────────────────────────────────────────────
    #  辅助与输出目标确定
    # ──────────────────────────────────────────────────────────

    def _get_out_file_path(self, in_file: Path) -> Path:
        if self.out_dir_mode.get() == 2 and self.custom_out_dir:
            return Path(self.custom_out_dir) / in_file.with_suffix('.md').name
        return in_file.with_suffix('.md')

    def _on_out_dir_mode_changed(self) -> None:
        if self.out_dir_mode.get() == 2:
            self.btn_browse_dir.config(state='normal')
            if not self.custom_out_dir:
                self._on_browse_out_dir()
        else:
            self.btn_browse_dir.config(state='disabled')

    def _on_browse_out_dir(self) -> None:
        chosen = filedialog.askdirectory(title='选择统一输出保存文件夹')
        if chosen:
            self.custom_out_dir = chosen
            p = Path(chosen)
            display_name = p.name if p.name else str(p)
            if len(display_name) > 15:
                display_name = display_name[:12] + '...'
            self.label_custom_dir.config(text=f'📁 {display_name}', foreground=COLORS['accent_light'])
        elif not self.custom_out_dir:
            self.out_dir_mode.set(1)
            self.btn_browse_dir.config(state='disabled')

    def _make_status_text(self, count: int) -> str:
        dnd = '已启用' if self._dnd_available else '未启用'
        return f'就绪 | 已选 {count} 个文件 | 拖放: {dnd} | 支持 .txt'

    def _log(self, msg: str, level: str = 'info') -> None:
        self.text_log.configure(state='normal')
        self.text_log.insert('end', msg + '\n', level)
        self.text_log.see('end')
        self.text_log.configure(state='disabled')
        self.update_idletasks()

    # ──────────────────────────────────────────────────────────
    #  预览逻辑
    # ──────────────────────────────────────────────────────────

    def _schedule_preview(self, _event=None) -> None:
        if self._preview_timer:
            self.after_cancel(self._preview_timer)
        self._preview_timer = self.after(200, self._update_preview)

    def _update_preview(self) -> None:
        sel = self.listbox.curselection()
        if not sel:
            self.lbl_preview_title.config(text='预览 - (请选择文件)')
            self._set_preview_text('')
            return

        idx = sel[0]
        file_path = Path(self.listbox.get(idx))
        if not file_path.is_file():
            self.lbl_preview_title.config(text='预览 - (文件不存在)')
            self._set_preview_text('')
            return

        def worker():
            from core.txt_converter import preview_conversion
            try:
                preview, enc = preview_conversion(
                    file_path,
                    mode=self.format_mode.get(),
                    auto_headers=self.auto_headers.get(),
                )
                self.after(0, lambda: self._apply_preview(file_path.name, enc, preview))
            except Exception as e:
                self.after(0, lambda: self._apply_preview(file_path.name, '未知', f'读取失败：{e}'))

        threading.Thread(target=worker, daemon=True).start()

    def _apply_preview(self, filename: str, encoding: str, text: str) -> None:
        self.lbl_preview_title.config(text=f'预览 - {filename} (编码: {encoding})')
        self._set_preview_text(text)

    def _set_preview_text(self, text: str) -> None:
        self.text_preview.configure(state='normal')
        self.text_preview.delete('1.0', 'end')
        self.text_preview.insert('1.0', text)
        self.text_preview.configure(state='disabled')

    # ──────────────────────────────────────────────────────────
    #  文件管理
    # ──────────────────────────────────────────────────────────

    def _add_files(self, paths) -> None:
        current = set(self.listbox.get(0, 'end'))
        added = 0
        for p in paths:
            f = Path(p)
            if f.is_file() and f.suffix.lower() in ACCEPTED_EXTENSIONS:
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
            self._log(f'已添加 {added} 个文本文件，共 {len(self.selected_files)} 个', 'highlight')
            if len(self.selected_files) == added:
                self.listbox.selection_set(0)
                self._schedule_preview()

    def _update_button_states(self) -> None:
        has_files = bool(self.selected_files)
        self.btn_convert.config(state='normal' if has_files else 'disabled')
        self.btn_clear.config(state='normal' if has_files else 'disabled')

    # ──────────────────────────────────────────────────────────
    #  事件处理与转换
    # ──────────────────────────────────────────────────────────

    def _on_select_files(self) -> None:
        files = filedialog.askopenfilenames(
            title='选择需要转换的 TXT 文件',
            filetypes=[
                ('文本文件', '*.txt'),
                ('所有文件', '*.*'),
            ],
        )
        if files:
            self._add_files(files)

    def _on_add_folder(self) -> None:
        folder = filedialog.askdirectory(title='选择文件夹（递归扫描所有子目录）')
        if not folder:
            return
        found: list[str] = []
        try:
            for child in Path(folder).rglob('*'):
                if child.is_file() and child.suffix.lower() in ACCEPTED_EXTENSIONS:
                    found.append(str(child))
        except Exception as e:
            self._log(f'扫描文件夹失败：{e}', 'error')
            return
        if found:
            self._add_files(found)
            self._log(f'从文件夹中扫描到 {len(found)} 个文件', 'highlight')
        else:
            self._log(f'该文件夹下未找到支持的文件类型', 'warning')

    def _on_clear(self) -> None:
        self.selected_files.clear()
        self.output_dirs.clear()
        self.generated_mds.clear()
        self.listbox.delete(0, 'end')
        self._set_preview_text('')
        self.lbl_preview_title.config(text='预览 - (请选择文件)')
        self.progress['value'] = 0
        self.label_progress.config(text='')
        self._update_button_states()
        self.label_status.config(text=self._make_status_text(0))
        self._log('已清空文件列表')

    def _on_drop(self, event) -> None:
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
                        if child.is_file() and child.suffix.lower() in ACCEPTED_EXTENSIONS:
                            flat_files.append(str(child))
                except Exception as e:
                    self._log(f'读取目录失败：{pth} → {e}', 'error')
            else:
                flat_files.append(str(pth))
        self._add_files(flat_files)

    def _on_cancel_convert(self) -> None:
        """用户点击取消转换。"""
        self._cancel_event.set()
        self._log('⚠️ 正在取消整理…', 'warning')

    def _on_start_convert(self) -> None:
        if not self.selected_files:
            messagebox.showwarning('提示', '请先选择文件。')
            return

        total = len(self.selected_files)
        self.output_dirs.clear()
        self.generated_mds.clear()
        self._cancel_event.clear()
        self.progress['value'] = 0
        self.progress['maximum'] = total

        self.btn_select.config(state='disabled')
        self.btn_add_folder.config(state='disabled')
        self.btn_convert.pack_forget()
        self.btn_cancel.pack(side='left', padx=2, after=self.btn_add_folder)
        self.btn_clear.config(state='disabled')
        self.label_status.config(text='正在整理中…')

        files_snapshot = list(self.selected_files)
        action = self.action_mode.get()
        mode_val = self.format_mode.get()
        auto_h = self.auto_headers.get()
        do_overwrite = self.overwrite_mode.get()

        def worker():
            from core.txt_converter import convert_file
            start_time_all = time.perf_counter()
            cancelled = False

            for idx, f in enumerate(files_snapshot, start=1):
                if self._cancel_event.is_set():
                    remaining = total - idx + 1
                    self._log(f'⚠️ 用户已取消转换，已跳过剩余 {remaining} 个文件', 'warning')
                    cancelled = True
                    break

                t0 = time.perf_counter()
                try:
                    ext = f.suffix.lower()
                    if ext not in ACCEPTED_EXTENSIONS:
                        self._log(f'⏭️ 跳过（不支持类型）：{f.name}', 'skip')
                        self._advance_progress(idx, total, f.name, 0)
                        continue

                    out_md = self._get_out_file_path(f)
                    out_md.parent.mkdir(parents=True, exist_ok=True)

                    if out_md.exists():
                        if do_overwrite:
                            try:
                                out_md.unlink()
                                self._log(f'已删除旧文件：{out_md.name}', 'skip')
                            except Exception as e:
                                self._log(f'❌ 无法删除已有文件：{out_md.name} → {e}', 'error')
                                self._advance_progress(idx, total, f.name, 0)
                                continue
                        else:
                            self._log(f'⏭️ 跳过（已存在）：{out_md.name}', 'skip')
                            self._advance_progress(idx, total, f.name, 0)
                            continue

                    self._log(f'正在整理：{f.name}')
                    # TXT 转 MD 纯 Python 操作，通常瞬间完成，无需超时包装
                    convert_file(f, out_md, mode=mode_val, auto_headers=auto_h)
                    elapsed = time.perf_counter() - t0

                    if out_md.exists():
                        self._log(f'✅ 完成：{out_md.name}（{elapsed:.2f}s）', 'success')
                        self.output_dirs.add(str(out_md.parent))
                        self.generated_mds.append(str(out_md))
                    else:
                        self._log(f'❌ 失败（未生成 MD）：{f.name}', 'error')
                except Exception as e:
                    elapsed = time.perf_counter() - t0
                    self._log(f'❌ 失败：{f.name} → {e}（{elapsed:.2f}s）', 'error')
                finally:
                    elapsed = time.perf_counter() - t0
                    self._advance_progress(idx, total, f.name, elapsed)

            total_elapsed = time.perf_counter() - start_time_all
            self.after(0, lambda: self._on_convert_done(action, total_elapsed, cancelled))

        threading.Thread(target=worker, daemon=True).start()

    def _advance_progress(self, idx: int, total: int, name: str, elapsed: float) -> None:
        self.progress['value'] = idx
        elapsed_str = f'（{elapsed:.2f}s）' if elapsed > 0 else ''
        self.label_progress.config(
            text=f'处理 {idx}/{total}: {name} {elapsed_str}',
        )
        self.update_idletasks()

    def _on_convert_done(self, action: int, total_elapsed: float, cancelled: bool = False) -> None:
        ok_count = len(self.generated_mds)
        total = len(self.selected_files)
        avg_str = f'，平均 {total_elapsed/ok_count:.2f}s/个' if ok_count > 0 else ''

        if cancelled:
            status_msg = f'整理已取消 — 成功 {ok_count}/{total} | 耗时 {total_elapsed:.1f}s{avg_str}'
            self.label_progress.config(text='已取消')
            self._log(f'⚠️ {status_msg}', 'warning')
        else:
            status_msg = f'整理完成 — 成功 {ok_count}/{total} | 总耗时 {total_elapsed:.1f}s{avg_str}'
            self.label_progress.config(text='全部完成')
            self._log(f'🎉 {status_msg}', 'success')

        self.label_status.config(text=status_msg)

        # 恢复 UI
        self.btn_cancel.pack_forget()
        self.btn_convert.pack(side='left', padx=2, after=self.btn_add_folder)
        self.btn_select.config(state='normal')
        self.btn_add_folder.config(state='normal')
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
        open_directories(list(dirs), log_cb=lambda msg: self._log(msg))

    def _select_generated_files(self) -> None:
        from core.explorer_utils import select_files_in_explorer
        if not self.generated_mds:
            self._log('本次未生成新的 Markdown 文件')
            return
        select_files_in_explorer(self.generated_mds, log_cb=lambda msg: self._log(msg))

    # ──────────────────────────────────────────────────────────
    #  列表排序（上移/下移）
    # ──────────────────────────────────────────────────────────

    def _on_move_up(self) -> None:
        sel = self.listbox.curselection()
        if not sel or sel[0] == 0:
            return
        idx = sel[0]
        # 交换 listbox
        text_above = self.listbox.get(idx - 1)
        text_cur = self.listbox.get(idx)
        self.listbox.delete(idx - 1, idx)
        self.listbox.insert(idx - 1, text_cur)
        self.listbox.insert(idx, text_above)
        # 交换 selected_files
        self.selected_files[idx - 1], self.selected_files[idx] = \
            self.selected_files[idx], self.selected_files[idx - 1]
        self.listbox.selection_set(idx - 1)
        self._schedule_preview()

    def _on_move_down(self) -> None:
        sel = self.listbox.curselection()
        if not sel or sel[-1] >= self.listbox.size() - 1:
            return
        idx = sel[-1]
        # 交换 listbox
        text_cur = self.listbox.get(idx)
        text_below = self.listbox.get(idx + 1)
        self.listbox.delete(idx, idx + 1)
        self.listbox.insert(idx, text_below)
        self.listbox.insert(idx + 1, text_cur)
        # 交换 selected_files
        self.selected_files[idx], self.selected_files[idx + 1] = \
            self.selected_files[idx + 1], self.selected_files[idx]
        self.listbox.selection_set(idx + 1)
        self._schedule_preview()

    # ──────────────────────────────────────────────────────────
    #  右键菜单与快捷键事件
    # ──────────────────────────────────────────────────────────

    def _on_delete_key(self, _event=None) -> None:
        selected_indices = self.listbox.curselection()
        if not selected_indices:
            return

        removed = 0
        for idx in sorted(selected_indices, reverse=True):
            file_path = Path(self.listbox.get(idx))
            if file_path in self.selected_files:
                self.selected_files.remove(file_path)
            out_md_str = str(self._get_out_file_path(file_path))
            if out_md_str in self.generated_mds:
                self.generated_mds.remove(out_md_str)
            self.listbox.delete(idx)
            removed += 1

        self._update_button_states()
        self.label_status.config(
            text=self._make_status_text(len(self.selected_files)),
        )
        self._schedule_preview()
        self._log(f'已从列表中移除 {removed} 个文件')

    def _on_double_click(self, _event=None) -> None:
        selected_indices = self.listbox.curselection()
        if not selected_indices:
            return
        idx = selected_indices[-1]
        file_path = Path(self.listbox.get(idx))

        out_md = self._get_out_file_path(file_path)
        target_path = out_md if out_md.is_file() else file_path

        if target_path.exists():
            try:
                os.startfile(str(target_path))
                self._log(f'已打开：{target_path.name}', 'highlight')
            except Exception as e:
                self._log(f'打开文件失败：{target_path.name} -> {e}', 'error')
        else:
            self._log(f'文件不存在：{target_path}', 'warning')

    def _on_locate_in_explorer(self) -> None:
        selected_indices = self.listbox.curselection()
        if not selected_indices:
            return
        idx = selected_indices[-1]
        file_path = Path(self.listbox.get(idx))

        if file_path.is_file():
            import subprocess
            try:
                subprocess.Popen(["explorer", "/select,", str(file_path)])
                self._log(f'已在资源管理器中定位：{file_path.name}', 'highlight')
            except Exception as e:
                self._log(f'定位失败：{file_path.name} -> {e}', 'error')

    def _on_right_click(self, event) -> None:
        clicked_idx = self.listbox.nearest(event.y)
        bbox = self.listbox.bbox(clicked_idx)
        if bbox and (bbox[1] <= event.y <= bbox[1] + bbox[3]):
            cur_sel = self.listbox.curselection()
            if clicked_idx not in cur_sel:
                self.listbox.selection_clear(0, 'end')
                self.listbox.selection_set(clicked_idx)
                self.listbox.activate(clicked_idx)
                self._schedule_preview()

        menu = tk.Menu(self, tearoff=0, bg=COLORS['bg_card'], fg=COLORS['text'],
                       activebackground=COLORS['accent'], activeforeground=COLORS['text_bright'])

        has_selection = bool(self.listbox.curselection())

        if has_selection:
            menu.add_command(label="打开/查看文件 (双击)", command=self._on_double_click)
            menu.add_command(label="在资源管理器中定位", command=self._on_locate_in_explorer)
            menu.add_separator()
            sel = self.listbox.curselection()
            can_up = sel and sel[0] > 0
            can_down = sel and sel[-1] < self.listbox.size() - 1
            menu.add_command(label="上移 ↑", command=self._on_move_up,
                             state='normal' if can_up else 'disabled')
            menu.add_command(label="下移 ↓", command=self._on_move_down,
                             state='normal' if can_down else 'disabled')
            menu.add_separator()
            menu.add_command(label="删除所选文件 (Delete)", command=self._on_delete_key)

        menu.add_command(label="清空列表", command=self._on_clear, state='normal' if self.selected_files else 'disabled')

        try:
            menu.tk_popup(event.x_root, event.y_root)
        finally:
            menu.grab_release()
