#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
FormatConverters Studio v2.0 — TXT 转 Markdown 标签页

支持 .txt 文件批量转换为 Markdown，具备实时预览面板。
提供三种格式模式：直接复制、保留换行、合并段内换行。
编码自动检测（UTF-8 / GBK / UTF-16 等）。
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

# 预览显示的最大行数
PREVIEW_MAX_LINES = 15


class TxtTab(ttk.Frame):
    """TXT → Markdown 批量转换标签页（含实时预览）。"""

    def __init__(self, parent: tk.Widget, dnd_available: bool = False):
        super().__init__(parent, style='TFrame')
        self._dnd_available = dnd_available

        self.selected_files: list[Path] = []
        self.output_dirs: set[str] = set()
        self.generated_files: list[str] = []

        # 格式模式：1=直接复制；2=保留换行；3=合并段内换行
        self.format_mode = tk.IntVar(value=2)
        # 完成后动作：1=仅打开目录；2=打开并选中
        self.action_mode = tk.IntVar(value=2)

        self._build_ui()

    # ──────────────────────────────────────────────────────────
    #  UI 构建
    # ──────────────────────────────────────────────────────────

    def _build_ui(self) -> None:
        """构建所有子控件。"""

        # ── 顶部工具栏 ──
        frm_toolbar = ttk.Frame(self)
        frm_toolbar.pack(fill='x', padx=12, pady=(10, 6))

        self.btn_select = ttk.Button(
            frm_toolbar, text='选择文件', command=self._on_select_files,
        )
        self.btn_select.pack(side='left')

        self.btn_convert = ttk.Button(
            frm_toolbar, text='开始转换', command=self._on_start_convert,
            state='disabled',
        )
        self.btn_convert.pack(side='left', padx=6)

        self.btn_clear = ttk.Button(
            frm_toolbar, text='清空列表', command=self._on_clear,
            style='Secondary.TButton', state='disabled',
        )
        self.btn_clear.pack(side='left', padx=(0, 8))

        # 格式模式单选
        sep1 = ttk.Separator(frm_toolbar, orient='vertical')
        sep1.pack(side='left', fill='y', padx=6, pady=2)

        ttk.Radiobutton(
            frm_toolbar, text='直接复制',
            variable=self.format_mode, value=1, command=self._on_format_option_changed,
        ).pack(side='left', padx=3)

        ttk.Radiobutton(
            frm_toolbar, text='保留换行',
            variable=self.format_mode, value=2, command=self._on_format_option_changed,
        ).pack(side='left', padx=3)

        ttk.Radiobutton(
            frm_toolbar, text='合并段内换行',
            variable=self.format_mode, value=3, command=self._on_format_option_changed,
        ).pack(side='left', padx=3)

        # 新增：智能章节识别选项
        self.auto_headers = tk.BooleanVar(value=True)
        self.chk_headers = ttk.Checkbutton(
            frm_toolbar, text='识别章节标题',
            variable=self.auto_headers, command=self._on_format_option_changed,
        )
        self.chk_headers.pack(side='left', padx=(8, 3))

        # 完成后动作
        sep2 = ttk.Separator(frm_toolbar, orient='vertical')
        sep2.pack(side='left', fill='y', padx=6, pady=2)

        ttk.Radiobutton(
            frm_toolbar, text='仅打开目录',
            variable=self.action_mode, value=1,
        ).pack(side='left', padx=3)

        ttk.Radiobutton(
            frm_toolbar, text='打开并选中',
            variable=self.action_mode, value=2,
        ).pack(side='left', padx=3)

        # ── 中部分栏：文件列表 + 预览面板 ──
        paned = ttk.PanedWindow(self, orient='horizontal')
        paned.pack(fill='both', expand=True, padx=12, pady=(0, 4))

        # 左侧 — 文件列表
        frm_left = ttk.Frame(paned)
        paned.add(frm_left, weight=1)

        self.listbox = tk.Listbox(
            frm_left,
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

        scrollbar_list = ttk.Scrollbar(
            frm_left, orient='vertical', command=self.listbox.yview,
        )
        scrollbar_list.pack(side='right', fill='y')
        self.listbox.config(yscrollcommand=scrollbar_list.set)

        # 列表选中事件 → 更新预览
        self.listbox.bind('<<ListboxSelect>>', self._on_listbox_select)

        # 绑定键盘和鼠标事件进行交互优化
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

        # 右侧 — 预览面板
        frm_right = ttk.Frame(paned)
        paned.add(frm_right, weight=1)

        self.label_preview_header = ttk.Label(
            frm_right,
            text='预览 — 请选择文件',
            style='Dim.TLabel',
            anchor='w',
        )
        self.label_preview_header.pack(fill='x', padx=4, pady=(4, 2))

        self.text_preview = tk.Text(
            frm_right,
            bg=COLORS['bg_card'],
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
            padx=8,
            pady=6,
        )
        self.text_preview.pack(fill='both', expand=True, padx=2, pady=(0, 2))

        scrollbar_preview = ttk.Scrollbar(
            frm_right, orient='vertical', command=self.text_preview.yview,
        )
        # 放在右侧的预览文本框内
        self.text_preview.config(yscrollcommand=scrollbar_preview.set)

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
    #  状态文本
    # ──────────────────────────────────────────────────────────

    def _make_status_text(self, count: int) -> str:
        dnd = '已启用' if self._dnd_available else '未启用'
        return f'就绪 | 已选 {count} 个文件 | 拖放: {dnd} | 支持 .txt | 编码自动检测'

    # ──────────────────────────────────────────────────────────
    #  日志
    # ──────────────────────────────────────────────────────────

    def _log(self, msg: str) -> None:
        """向日志文本框追加一行消息。"""
        self.text_log.configure(state='normal')
        self.text_log.insert('end', msg + '\n')
        self.text_log.see('end')
        self.text_log.configure(state='disabled')
        self.update_idletasks()

    # ──────────────────────────────────────────────────────────
    #  文件管理
    # ──────────────────────────────────────────────────────────

    def _add_files(self, paths) -> None:
        """向列表中添加文件（去重，仅接受 .txt）。"""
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
            self._log(f'已添加 {added} 个文件，共 {len(self.selected_files)} 个')

    def _update_button_states(self) -> None:
        has_files = bool(self.selected_files)
        self.btn_convert.config(state='normal' if has_files else 'disabled')
        self.btn_clear.config(state='normal' if has_files else 'disabled')

    # ──────────────────────────────────────────────────────────
    #  事件处理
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

    def _on_clear(self) -> None:
        self.selected_files.clear()
        self.output_dirs.clear()
        self.generated_files.clear()
        self.listbox.delete(0, 'end')
        self.progress['value'] = 0
        self.label_progress.config(text='')
        self._update_button_states()
        self.label_status.config(text=self._make_status_text(0))
        self._clear_preview()
        self._log('已清空文件列表')

    def _on_drop(self, event) -> None:
        """处理拖放事件。"""
        try:
            raw_paths = self.tk.splitlist(event.data)
        except Exception:
            raw_paths = [event.data]

        flat_files: list[str] = []
        for p in raw_paths:
            pth = Path(p)
            if pth.is_dir():
                try:
                    for child in pth.iterdir():
                        if child.is_file() and child.suffix.lower() in ACCEPTED_EXTENSIONS:
                            flat_files.append(str(child))
                except Exception as e:
                    self._log(f'读取目录失败：{pth} → {e}')
            else:
                flat_files.append(str(pth))
        self._add_files(flat_files)

    def _on_listbox_select(self, _event=None) -> None:
        """列表选中时更新预览面板。"""
        sel = self.listbox.curselection()
        if not sel:
            return
        # 取最后选中的条目进行预览
        idx = sel[-1]
        filepath_str = self.listbox.get(idx)
        filepath = Path(filepath_str)
        if not filepath.is_file():
            self._set_preview_error(f'文件不存在：{filepath.name}')
            return
        self._update_preview(filepath)

    # ──────────────────────────────────────────────────────────
    #  预览面板
    # ──────────────────────────────────────────────────────────

    def _clear_preview(self) -> None:
        """清空预览面板。"""
        self.label_preview_header.config(text='预览 — 请选择文件')
        self.text_preview.configure(state='normal')
        self.text_preview.delete('1.0', 'end')
        self.text_preview.configure(state='disabled')

    def _set_preview_error(self, msg: str) -> None:
        """在预览面板显示错误信息。"""
        self.label_preview_header.config(text='预览 — 错误')
        self.text_preview.configure(state='normal')
        self.text_preview.delete('1.0', 'end')
        self.text_preview.insert('1.0', msg)
        self.text_preview.configure(state='disabled')

    def _update_preview(self, filepath: Path) -> None:
        """读取文件并在预览面板中显示转换后的前 N 行。"""
        try:
            from core.txt_converter import preview_conversion
            mode = self.format_mode.get()
            preview_text, encoding = preview_conversion(
                filepath, mode=mode, max_lines=PREVIEW_MAX_LINES,
                auto_headers=self.auto_headers.get(),
            )
        except ImportError:
            # core.txt_converter 尚不可用时的内联预览
            preview_text, encoding = self._fallback_preview(filepath)
        except Exception as e:
            self._set_preview_error(f'预览失败：{e}')
            return

        self.label_preview_header.config(
            text=f'预览 — {filepath.name}（编码: {encoding}）',
        )
        self.text_preview.configure(state='normal')
        self.text_preview.delete('1.0', 'end')
        self.text_preview.insert('1.0', preview_text)
        self.text_preview.configure(state='disabled')

    def _fallback_preview(self, filepath: Path) -> tuple[str, str]:
        """当 core.txt_converter 不可用时的内联预览方案。"""
        encoding = 'utf-8'
        text = ''

        # 尝试检测编码
        try:
            import chardet
            with open(filepath, 'rb') as f:
                raw = f.read(1024 * 100)
                det = chardet.detect(raw)
                encoding = det.get('encoding', 'utf-8') or 'utf-8'
                if encoding.lower() == 'ascii':
                    encoding = 'utf-8'
        except Exception:
            pass

        # 读取文件
        for enc in ([encoding] if encoding else []) + ['utf-8', 'gbk', 'utf-16', 'latin-1']:
            try:
                with open(filepath, 'r', encoding=enc, errors='strict') as f:
                    text = f.read()
                    encoding = enc
                    break
            except (UnicodeDecodeError, LookupError):
                continue
        else:
            with open(filepath, 'r', encoding='utf-8', errors='replace') as f:
                text = f.read()
                encoding = 'utf-8 (替代模式)'

        # 应用格式转换
        mode = self.format_mode.get()
        if mode == 2:
            lines = text.splitlines()
            text = '\n'.join(line + '  ' for line in lines)
        elif mode == 3:
            text = text.replace('\r\n', '\n')
            paragraphs = text.split('\n\n')
            processed = []
            for para in paragraphs:
                cleaned = ' '.join(
                    line.strip() for line in para.split('\n') if line.strip()
                )
                if cleaned:
                    processed.append(cleaned)
            text = '\n\n'.join(processed)

        # 截取前 N 行
        lines = text.splitlines()
        if len(lines) > PREVIEW_MAX_LINES:
            preview = '\n'.join(lines[:PREVIEW_MAX_LINES])
            preview += f'\n\n… 共 {len(lines)} 行，仅显示前 {PREVIEW_MAX_LINES} 行'
        else:
            preview = '\n'.join(lines)

        return preview, encoding

    # ──────────────────────────────────────────────────────────
    #  转换逻辑
    # ──────────────────────────────────────────────────────────

    def _on_start_convert(self) -> None:
        if not self.selected_files:
            messagebox.showwarning('提示', '请先选择文件。')
            return

        total = len(self.selected_files)
        self.output_dirs.clear()
        self.generated_files.clear()
        self.progress['value'] = 0
        self.progress['maximum'] = total

        # 锁定 UI
        self.btn_select.config(state='disabled')
        self.btn_convert.config(state='disabled')
        self.btn_clear.config(state='disabled')
        self.label_status.config(text='正在转换中…')

        files_snapshot = list(self.selected_files)
        fmt_mode = self.format_mode.get()
        action = self.action_mode.get()

        def worker():
            for idx, f in enumerate(files_snapshot, start=1):
                t0 = time.perf_counter()
                try:
                    if f.suffix.lower() not in ACCEPTED_EXTENSIONS:
                        self._log(f'跳过（不支持类型）：{f.name}')
                        self._advance_progress(idx, total, f.name, 0)
                        continue

                    out_md = f.with_suffix('.md')
                    if out_md.exists():
                        self._log(f'跳过（已存在）：{out_md.name}')
                        self._advance_progress(idx, total, f.name, 0)
                        continue

                    self._log(f'正在转换：{f.name}')

                    try:
                        from core.txt_converter import convert_file
                        convert_file(f, out_md, mode=fmt_mode, auto_headers=self.auto_headers.get())
                        encoding_info = ''
                    except ImportError:
                        # 内联转换（当 core.txt_converter 不可用时）
                        encoding_info = self._fallback_convert(f, out_md, fmt_mode)

                    elapsed = time.perf_counter() - t0

                    if out_md.exists():
                        enc_hint = f'，{encoding_info}' if encoding_info else ''
                        self._log(f'✅ 完成：{out_md.name}（{elapsed:.1f}s{enc_hint}）')
                        self.output_dirs.add(str(out_md.parent))
                        self.generated_files.append(str(out_md))
                    else:
                        self._log(f'❌ 失败（未生成 .md）：{f.name}')
                except Exception as e:
                    elapsed = time.perf_counter() - t0
                    self._log(f'❌ 失败：{f.name} → {e}（{elapsed:.1f}s）')
                finally:
                    elapsed = time.perf_counter() - t0
                    self._advance_progress(idx, total, f.name, elapsed)

            # 回到主线程
            self.after(0, lambda: self._on_convert_done(action))

        threading.Thread(target=worker, daemon=True).start()

    def _fallback_convert(self, src: Path, dst: Path, mode: int) -> str:
        """当 core.txt_converter 不可用时的内联转换。返回编码信息字符串。"""
        encoding = 'utf-8'

        # 检测编码
        try:
            import chardet
            with open(src, 'rb') as f:
                raw = f.read(1024 * 100)
                det = chardet.detect(raw)
                encoding = det.get('encoding', 'utf-8') or 'utf-8'
                if encoding.lower() == 'ascii':
                    encoding = 'utf-8'
        except Exception:
            pass

        # 读取
        text = ''
        for enc in ([encoding] if encoding else []) + ['utf-8', 'gbk', 'utf-16', 'latin-1']:
            try:
                with open(src, 'r', encoding=enc, errors='strict') as f:
                    text = f.read()
                    encoding = enc
                    break
            except (UnicodeDecodeError, LookupError):
                continue
        else:
            with open(src, 'r', encoding='utf-8', errors='replace') as f:
                text = f.read()
                encoding = 'utf-8 (替代模式)'

        # 格式转换
        if mode == 2:
            lines = text.splitlines()
            text = '\n'.join(line + '  ' for line in lines)
        elif mode == 3:
            text = text.replace('\r\n', '\n')
            paragraphs = text.split('\n\n')
            processed = []
            for para in paragraphs:
                cleaned = ' '.join(
                    line.strip() for line in para.split('\n') if line.strip()
                )
                if cleaned:
                    processed.append(cleaned)
            text = '\n\n'.join(processed)

        # 写入（统一 UTF-8）
        with open(dst, 'w', encoding='utf-8') as f:
            f.write(text)

        return f'编码: {encoding}'

    def _advance_progress(self, idx: int, total: int, name: str, elapsed: float) -> None:
        """更新进度条和进度标签。"""
        self.progress['value'] = idx
        elapsed_str = f'（{elapsed:.1f}s）' if elapsed > 0 else ''
        self.label_progress.config(
            text=f'处理 {idx}/{total}: {name} {elapsed_str}',
        )
        self.update_idletasks()

    def _on_convert_done(self, action: int) -> None:
        """全部转换完成后的 UI 恢复和后续动作。"""
        ok_count = len(self.generated_files)
        total = len(self.selected_files)
        self.label_status.config(text=f'转换完成 — 成功 {ok_count}/{total}')
        self.label_progress.config(text='全部完成')
        self.btn_select.config(state='normal')
        self.btn_convert.config(state='normal')
        self.btn_clear.config(state='normal')

        if action == 1:
            self._log('完成后动作：仅打开输出目录')
            self._open_output_dirs()
        elif action == 2:
            self._log('完成后动作：打开并选中 MD 文件')
            self._select_generated_files()

    # ──────────────────────────────────────────────────────────
    #  后续动作
    # ──────────────────────────────────────────────────────────

    def _open_output_dirs(self) -> None:
        """打开所有输出目录。"""
        from core.explorer_utils import open_directories
        dirs = self.output_dirs if self.output_dirs else {
            str(f.parent) for f in self.selected_files
        }
        if not dirs:
            self._log('没有可打开的目录')
            return
        open_directories(list(dirs), log_cb=self._log)

    def _select_generated_files(self) -> None:
        """在资源管理器中选中本次生成的 MD 文件。"""
        from core.explorer_utils import select_files_in_explorer
        if not self.generated_files:
            self._log('本次未生成新的 Markdown 文件')
            return
        select_files_in_explorer(self.generated_files, log_cb=self._log)

    # ──────────────────────────────────────────────────────────
    #  右键菜单、快捷键事件与实时联动处理
    # ──────────────────────────────────────────────────────────

    def _on_format_option_changed(self) -> None:
        """格式选项（模式、章节识别）改变时，如果列表有选中项，则刷新预览。"""
        # 模式1（直接复制）下禁用“识别章节标题”复选框，因为不需要重排
        if self.format_mode.get() == 1:
            self.chk_headers.config(state='disabled')
        else:
            self.chk_headers.config(state='normal')

        sel = self.listbox.curselection()
        if sel:
            idx = sel[-1]
            filepath = Path(self.listbox.get(idx))
            if filepath.is_file():
                self._update_preview(filepath)

    def _on_delete_key(self, _event=None) -> None:
        """从列表中删除当前选中的文件项。"""
        selected_indices = self.listbox.curselection()
        if not selected_indices:
            return

        # 倒序删除以避免索引漂移
        removed = 0
        for idx in sorted(selected_indices, reverse=True):
            file_path = Path(self.listbox.get(idx))
            if file_path in self.selected_files:
                self.selected_files.remove(file_path)
            # 同时也清除缓存的目标 Markdown 状态
            out_md_str = str(file_path.with_suffix('.md'))
            if out_md_str in self.generated_files:
                self.generated_files.remove(out_md_str)
            self.listbox.delete(idx)
            removed += 1

        self._update_button_states()
        self.label_status.config(
            text=self._make_status_text(len(self.selected_files)),
        )
        self._clear_preview()
        self._log(f'已从列表中移除 {removed} 个文件')

    def _on_double_click(self, _event=None) -> None:
        """双击列表项打开文件：若对应的 Markdown 已存在则直接打开，否则打开源文本。"""
        selected_indices = self.listbox.curselection()
        if not selected_indices:
            return
        idx = selected_indices[-1]
        file_path = Path(self.listbox.get(idx))

        # 检查是否已转换出 Markdown
        out_md = file_path.with_suffix('.md')
        target_path = out_md if out_md.is_file() else file_path

        if target_path.exists():
            try:
                os.startfile(str(target_path))
                self._log(f'已打开：{target_path.name}')
            except Exception as e:
                self._log(f'打开文件失败：{target_path.name} -> {e}')
        else:
            self._log(f'文件不存在：{target_path}')

    def _on_locate_in_explorer(self) -> None:
        """在 Windows 资源管理器中选中并高亮该文件。"""
        selected_indices = self.listbox.curselection()
        if not selected_indices:
            return
        idx = selected_indices[-1]
        file_path = Path(self.listbox.get(idx))

        if file_path.is_file():
            import subprocess
            try:
                subprocess.Popen(["explorer", "/select,", str(file_path)])
                self._log(f'已在资源管理器中定位：{file_path.name}')
            except Exception as e:
                self._log(f'定位失败：{file_path.name} -> {e}')

    def _on_right_click(self, event) -> None:
        """处理右键点击，弹出上下文菜单。"""
        clicked_idx = self.listbox.nearest(event.y)
        bbox = self.listbox.bbox(clicked_idx)
        if bbox:
            if bbox[1] <= event.y <= bbox[1] + bbox[3]:
                cur_sel = self.listbox.curselection()
                if clicked_idx not in cur_sel:
                    self.listbox.selection_clear(0, 'end')
                    self.listbox.selection_set(clicked_idx)
                    self.listbox.activate(clicked_idx)

        # 构建右键菜单
        menu = tk.Menu(self, tearoff=0, bg=COLORS['bg_card'], fg=COLORS['text'],
                       activebackground=COLORS['accent'], activeforeground=COLORS['text_bright'])

        has_selection = bool(self.listbox.curselection())

        if has_selection:
            menu.add_command(label="打开/查看文件 (双击)", command=self._on_double_click)
            menu.add_command(label="在资源管理器中定位", command=self._on_locate_in_explorer)
            menu.add_separator()
            menu.add_command(label="删除所选文件 (Delete)", command=self._on_delete_key)

        menu.add_command(label="清空列表", command=self._on_clear, state='normal' if self.selected_files else 'disabled')

        try:
            menu.tk_popup(event.x_root, event.y_root)
        finally:
            menu.grab_release()
