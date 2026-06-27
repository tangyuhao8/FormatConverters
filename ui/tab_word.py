#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
FormatConverters Studio — Word 转 PDF 标签页

支持 .docx / .doc / .txt 文件通过 Word COM 批量转换为 PDF。
具备文件拖放、自定义保存路径、进度显示、日志输出和资源管理器集成。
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
ACCEPTED_EXTENSIONS = ('.docx', '.doc', '.txt')


class WordTab(ttk.Frame):
    """Word / 文本 → PDF 批量转换标签页。"""

    def __init__(self, parent: tk.Widget, dnd_available: bool = False):
        super().__init__(parent, style='TFrame')
        self._dnd_available = dnd_available

        self.selected_files: list[Path] = []
        self.output_dirs: set[str] = set()
        self.generated_pdfs: list[str] = []

        # 完成后动作：1=仅打开目录；2=打开并选中文件
        self.action_mode = tk.IntVar(value=2)
        # 输出路径模式：1=原文件目录；2=自定义目录
        self.out_dir_mode = tk.IntVar(value=1)
        self.custom_out_dir: str = ""

        self._build_ui()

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

        self.btn_convert = ttk.Button(
            frm_toolbar, text='开始转换', command=self._on_start_convert,
            state='disabled',
        )
        self.btn_convert.pack(side='left', padx=6)

        self.btn_clear = ttk.Button(
            frm_toolbar, text='清空列表', command=self._on_clear,
            style='Secondary.TButton', state='disabled',
        )
        self.btn_clear.pack(side='left', padx=(0, 12))

        # 完成后动作单选
        sep = ttk.Separator(frm_toolbar, orient='vertical')
        sep.pack(side='left', fill='y', padx=8, pady=2)

        ttk.Radiobutton(
            frm_toolbar, text='仅打开目录',
            variable=self.action_mode, value=1,
        ).pack(side='left', padx=4)

        ttk.Radiobutton(
            frm_toolbar, text='打开并选中 PDF',
            variable=self.action_mode, value=2,
        ).pack(side='left', padx=4)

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
            frm_output, text='未选择文件夹', style='Dim.TLabel', width=32, anchor='w'
        )
        self.label_custom_dir.pack(side='left', padx=4)

        self.btn_browse_dir = ttk.Button(
            frm_output, text='浏览...', style='Secondary.TButton',
            command=self._on_browse_out_dir, state='disabled',
        )
        self.btn_browse_dir.pack(side='left', padx=2)

        # ── 文件列表 ──
        frm_list = ttk.Frame(self)
        frm_list.pack(fill='both', expand=True, padx=12, pady=(0, 4))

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

        scrollbar = ttk.Scrollbar(
            frm_list, orient='vertical', command=self.listbox.yview,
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
    #  辅助与输出目标确定
    # ──────────────────────────────────────────────────────────

    def _get_out_file_path(self, in_file: Path) -> Path:
        """获取目标 PDF 保存路径（根据当前单选模式判断）。"""
        if self.out_dir_mode.get() == 2 and self.custom_out_dir:
            return Path(self.custom_out_dir) / in_file.with_suffix('.pdf').name
        return in_file.with_suffix('.pdf')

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
            if len(display_name) > 25:
                display_name = display_name[:22] + '...'
            self.label_custom_dir.config(text=f'📁 {display_name}', foreground=COLORS['accent_light'])
        elif not self.custom_out_dir:
            self.out_dir_mode.set(1)
            self.btn_browse_dir.config(state='disabled')

    def _make_status_text(self, count: int) -> str:
        dnd = '已启用' if self._dnd_available else '未启用'
        return f'就绪 | 已选 {count} 个文件 | 拖放: {dnd} | 支持 .docx / .doc / .txt'

    def _log(self, msg: str) -> None:
        self.text_log.configure(state='normal')
        self.text_log.insert('end', msg + '\n')
        self.text_log.see('end')
        self.text_log.configure(state='disabled')
        self.update_idletasks()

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
            self._log(f'已添加 {added} 个文件，共 {len(self.selected_files)} 个')

    def _update_button_states(self) -> None:
        has_files = bool(self.selected_files)
        self.btn_convert.config(state='normal' if has_files else 'disabled')
        self.btn_clear.config(state='normal' if has_files else 'disabled')

    # ──────────────────────────────────────────────────────────
    #  事件处理与转换
    # ──────────────────────────────────────────────────────────

    def _on_select_files(self) -> None:
        files = filedialog.askopenfilenames(
            title='选择需要转换的文件',
            filetypes=[
                ('Word 和文本文件', '*.docx *.doc *.txt'),
                ('Word 文档', '*.docx *.doc'),
                ('文本文件', '*.txt'),
                ('所有文件', '*.*'),
            ],
        )
        if files:
            self._add_files(files)

    def _on_clear(self) -> None:
        self.selected_files.clear()
        self.output_dirs.clear()
        self.generated_pdfs.clear()
        self.listbox.delete(0, 'end')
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
                    for child in pth.iterdir():
                        if child.is_file() and child.suffix.lower() in ACCEPTED_EXTENSIONS:
                            flat_files.append(str(child))
                except Exception as e:
                    self._log(f'读取目录失败：{pth} → {e}')
            else:
                flat_files.append(str(pth))
        self._add_files(flat_files)

    def _on_start_convert(self) -> None:
        if not self.selected_files:
            messagebox.showwarning('提示', '请先选择文件。')
            return

        total = len(self.selected_files)
        self.output_dirs.clear()
        self.generated_pdfs.clear()
        self.progress['value'] = 0
        self.progress['maximum'] = total

        # 锁定 UI
        self.btn_select.config(state='disabled')
        self.btn_convert.config(state='disabled')
        self.btn_clear.config(state='disabled')
        self.label_status.config(text='正在转换中…')

        files_snapshot = list(self.selected_files)
        action = self.action_mode.get()

        def worker():
            from core.word_converter import WordCOMConverter
            converter = WordCOMConverter(log_cb=self._log)
            start_time_all = time.perf_counter()
            try:
                converter.start()
                for idx, f in enumerate(files_snapshot, start=1):
                    t0 = time.perf_counter()
                    try:
                        ext = f.suffix.lower()
                        if ext not in ACCEPTED_EXTENSIONS:
                            self._log(f'跳过（不支持类型）：{f.name}')
                            self._advance_progress(idx, total, f.name, 0)
                            continue

                        out_pdf = self._get_out_file_path(f)
                        out_pdf.parent.mkdir(parents=True, exist_ok=True)

                        if out_pdf.exists():
                            self._log(f'跳过（已存在）：{out_pdf.name}')
                            self._advance_progress(idx, total, f.name, 0)
                            continue

                        self._log(f'正在转换：{f.name}')
                        converter.convert_one(f, out_pdf)
                        elapsed = time.perf_counter() - t0

                        if out_pdf.exists():
                            self._log(f'✅ 完成：{out_pdf.name}（{elapsed:.1f}s）')
                            self.output_dirs.add(str(out_pdf.parent))
                            self.generated_pdfs.append(str(out_pdf))
                        else:
                            self._log(f'❌ 失败（未生成 PDF）：{f.name}')
                    except Exception as e:
                        elapsed = time.perf_counter() - t0
                        self._log(f'❌ 失败：{f.name} → {e}（{elapsed:.1f}s）')
                    finally:
                        elapsed = time.perf_counter() - t0
                        self._advance_progress(idx, total, f.name, elapsed)
            finally:
                converter.stop()

            total_elapsed = time.perf_counter() - start_time_all
            self.after(0, lambda: self._on_convert_done(action, total_elapsed))

        threading.Thread(target=worker, daemon=True).start()

    def _advance_progress(self, idx: int, total: int, name: str, elapsed: float) -> None:
        self.progress['value'] = idx
        elapsed_str = f'（{elapsed:.1f}s）' if elapsed > 0 else ''
        self.label_progress.config(
            text=f'处理 {idx}/{total}: {name} {elapsed_str}',
        )
        self.update_idletasks()

    def _on_convert_done(self, action: int, total_elapsed: float) -> None:
        ok_count = len(self.generated_pdfs)
        total = len(self.selected_files)
        avg_str = f'，平均 {total_elapsed/ok_count:.1f}s/个' if ok_count > 0 else ''
        
        status_msg = f'转换完成 — 成功 {ok_count}/{total} | 总耗时 {total_elapsed:.1f}s{avg_str}'
        self.label_status.config(text=status_msg)
        self.label_progress.config(text='全部完成')
        self._log(f'🎉 {status_msg}')

        self.btn_select.config(state='normal')
        self.btn_convert.config(state='normal')
        self.btn_clear.config(state='normal')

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
        open_directories(list(dirs), log_cb=self._log)

    def _select_generated_files(self) -> None:
        from core.explorer_utils import select_files_in_explorer
        if not self.generated_pdfs:
            self._log('本次未生成新的 PDF 文件')
            return
        select_files_in_explorer(self.generated_pdfs, log_cb=self._log)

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
            out_pdf_str = str(self._get_out_file_path(file_path))
            if out_pdf_str in self.generated_pdfs:
                self.generated_pdfs.remove(out_pdf_str)
            self.listbox.delete(idx)
            removed += 1

        self._update_button_states()
        self.label_status.config(
            text=self._make_status_text(len(self.selected_files)),
        )
        self._log(f'已从列表中移除 {removed} 个文件')

    def _on_double_click(self, _event=None) -> None:
        selected_indices = self.listbox.curselection()
        if not selected_indices:
            return
        idx = selected_indices[-1]
        file_path = Path(self.listbox.get(idx))

        out_pdf = self._get_out_file_path(file_path)
        target_path = out_pdf if out_pdf.is_file() else file_path

        if target_path.exists():
            try:
                os.startfile(str(target_path))
                self._log(f'已打开：{target_path.name}')
            except Exception as e:
                self._log(f'打开文件失败：{target_path.name} -> {e}')
        else:
            self._log(f'文件不存在：{target_path}')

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
                self._log(f'已在资源管理器中定位：{file_path.name}')
            except Exception as e:
                self._log(f'定位失败：{file_path.name} -> {e}')

    def _on_right_click(self, event) -> None:
        clicked_idx = self.listbox.nearest(event.y)
        bbox = self.listbox.bbox(clicked_idx)
        if bbox and (bbox[1] <= event.y <= bbox[1] + bbox[3]):
            cur_sel = self.listbox.curselection()
            if clicked_idx not in cur_sel:
                self.listbox.selection_clear(0, 'end')
                self.listbox.selection_set(clicked_idx)
                self.listbox.activate(clicked_idx)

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
