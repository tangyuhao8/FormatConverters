#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import os
import time
import subprocess
from pathlib import Path
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

# ============ 可选：拖拽支持（tkinterdnd2） ============
DND_AVAILABLE = False
try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
    DND_AVAILABLE = True
except Exception:
    DND_AVAILABLE = False


# ============ Shell COM：打开资源管理器并多选 ============
def select_in_explorer_via_com(dir_path: str, file_names: list) -> bool:
    """
    用 Shell.Application COM 打开资源管理器并在其中多选文件，与 Doc2Pdf 逻辑保持一致。
    """
    import pythoncom
    from win32com.client import Dispatch

    target = os.path.normcase(dir_path)
    pythoncom.CoInitialize()
    try:
        shell = Dispatch("Shell.Application")
        win = None
        try:
            for _ in range(10):
                try:
                    for w in shell.Windows():
                        try:
                            p = w.Document.Folder.Self.Path
                            if p and os.path.normcase(p) == target:
                                win = w
                                break
                        except Exception:
                            pass
                    if win:
                        break
                    time.sleep(0.1)
                except Exception:
                    break
        except Exception:
            pass

        if not win:
            shell.Explore(dir_path)
            for _ in range(60):
                time.sleep(0.1)
                try:
                    for w in shell.Windows():
                        try:
                            p = w.Document.Folder.Self.Path
                            if p and os.path.normcase(p) == target:
                                win = w
                                break
                        except Exception:
                            pass
                    if win:
                        break
                except Exception:
                    pass

        if not win:
            return False

        view = win.Document
        ns = shell.NameSpace(dir_path)
        if not view or not ns:
            return False

        selected = 0
        for name in file_names:
            try:
                item = ns.ParseName(name)
                if item is not None:
                    view.SelectItem(item, 1)
                    selected += 1
            except Exception:
                pass
        return selected > 0
    finally:
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass


# ============ 文本读取与编码检测 ============
def read_text_with_encoding(file_path: Path):
    """
    尝试读取文本，自动检测编码（支持 chardet, UTF-8, GBK 等）。
    """
    # 优先尝试使用 chardet 检测编码
    try:
        import chardet
        with open(file_path, 'rb') as f:
            raw_data = f.read(1024 * 100)  # 读取前 100KB 进行检测
            result = chardet.detect(raw_data)
            encoding = result['encoding']
            if encoding:
                # ASCII 是 UTF-8 的子集，优先使用 UTF-8
                if encoding.lower() == 'ascii':
                    encoding = 'utf-8'
                with open(file_path, 'r', encoding=encoding, errors='replace') as f_in:
                    return f_in.read(), encoding
    except Exception:
        pass

    # 备用方案：常用编码轮询尝试
    encodings = ['utf-8', 'gbk', 'utf-16', 'utf-8-sig', 'latin-1']
    for enc in encodings:
        try:
            with open(file_path, 'r', encoding=enc) as f_in:
                return f_in.read(), enc
        except UnicodeDecodeError:
            continue

    # 兜底方案：强制以 UTF-8 读取，替换无法解析的字符
    with open(file_path, 'r', encoding='utf-8', errors='replace') as f_in:
        return f_in.read(), 'utf-8 (替代模式)'


def convert_txt_to_md_content(text: str, mode: int) -> str:
    """
    根据选择的模式，将纯文本内容转换为 Markdown 格式内容。
    - Mode 1: 直接复制内容。
    - Mode 2: 保留所有换行（在行尾添加两个空格，使 Markdown 渲染时换行）。
    - Mode 3: 段落重构（合并单行换行，只有空行才作为新段落分段）。
    """
    if mode == 1:
        return text
    elif mode == 2:
        # 行尾添加双空格
        lines = text.splitlines()
        formatted_lines = [line + "  " for line in lines]
        return "\n".join(formatted_lines)
    elif mode == 3:
        # 规范化换行符
        text = text.replace('\r\n', '\n')
        # 用双换行符分割段落
        paragraphs = text.split('\n\n')
        processed_paragraphs = []
        for para in paragraphs:
            # 将每个段落内部的单行换行连接为一个长行，去除首尾空白
            cleaned_para = " ".join([line.strip() for line in para.split('\n') if line.strip()])
            if cleaned_para:
                processed_paragraphs.append(cleaned_para)
        return "\n\n".join(processed_paragraphs)
    return text


# ============ GUI ============

BaseTk = TkinterDnD.Tk if DND_AVAILABLE else tk.Tk

class App(BaseTk):
    def __init__(self):
        super().__init__()
        self.title("批量文本转 Markdown（TXT to MD）")
        self.geometry("960x660")
        self.resizable(True, True)

        self.selected_files = []
        self.output_dirs = set()
        self.generated_files = []

        # 换行处理模式：1=直接复制；2=行尾加双空格保留换行（默认）；3=段落重构（合并单换行）
        self.format_mode = tk.IntVar(value=2)
        # 完成后动作：1=仅打开目录；2=打开并多选，默认 2
        self.action_mode = tk.IntVar(value=2)

        # 顶部工具栏
        frm_top = ttk.Frame(self)
        frm_top.pack(fill="x", padx=12, pady=10)

        self.btn_select = ttk.Button(frm_top, text="选择 TXT 文件（多选）", command=self.select_files)
        self.btn_select.pack(side="left")

        self.btn_convert = ttk.Button(frm_top, text="开始转换", command=self.start_convert, state="disabled")
        self.btn_convert.pack(side="left", padx=8)

        # 转换选项
        frm_opts = ttk.LabelFrame(frm_top, text="换行处理方式")
        frm_opts.pack(side="left", padx=8)

        ttk.Radiobutton(frm_opts, text="直接复制", variable=self.format_mode, value=1).pack(side="left", padx=4)
        ttk.Radiobutton(frm_opts, text="保留换行(行尾加空格)", variable=self.format_mode, value=2).pack(side="left", padx=4)
        ttk.Radiobutton(frm_opts, text="合并段内换行", variable=self.format_mode, value=3).pack(side="left", padx=4)

        # 完成后动作
        frm_action = ttk.LabelFrame(frm_top, text="完成后动作")
        frm_action.pack(side="left", padx=8)

        ttk.Radiobutton(frm_action, text="仅打开目录", variable=self.action_mode, value=1).pack(side="left", padx=4)
        ttk.Radiobutton(frm_action, text="打开并选中", variable=self.action_mode, value=2).pack(side="left", padx=4)

        dnd_hint = "已启用拖拽" if DND_AVAILABLE else "拖拽未启用（pip install tkinterdnd2）"
        self.label_status = ttk.Label(self, text=f"准备就绪｜{dnd_hint}｜支持 UTF-8/GBK 编码自适应检测")
        self.label_status.pack(fill="x", padx=12, pady=(0, 5))

        # 中部：列表框
        frm_mid = ttk.Frame(self)
        frm_mid.pack(fill="both", expand=True, padx=12, pady=(0, 8))

        self.listbox = tk.Listbox(frm_mid, selectmode=tk.EXTENDED)
        self.listbox.pack(side="left", fill="both", expand=True)

        scrollbar = ttk.Scrollbar(frm_mid, orient="vertical", command=self.listbox.yview)
        scrollbar.pack(side="right", fill="y")
        self.listbox.config(yscrollcommand=scrollbar.set)

        if DND_AVAILABLE:
            self.listbox.drop_target_register(DND_FILES)
            self.listbox.dnd_bind("<<Drop>>", self.on_drop)
            self.drop_target_register(DND_FILES)
            self.dnd_bind("<<Drop>>", self.on_drop)

        # 日志窗口
        frm_log = ttk.LabelFrame(self, text="日志")
        frm_log.pack(fill="both", expand=False, padx=12, pady=(0, 12))
        self.text_log = tk.Text(frm_log, height=12)
        self.text_log.pack(fill="both", expand=True)

        # 底部：进度条与操作
        frm_bottom = ttk.Frame(self)
        frm_bottom.pack(fill="x", padx=12, pady=(0, 12))

        self.progress = ttk.Progressbar(frm_bottom, orient="horizontal", mode="determinate")
        self.progress.pack(side="left", fill="x", expand=True)

        self.btn_open_dirs = ttk.Button(frm_bottom, text="打开输出目录", command=self.open_output_dirs, state="disabled")
        self.btn_open_dirs.pack(side="left", padx=6)

        self.btn_select_files = ttk.Button(
            frm_bottom, text="按文件夹打开并多选本次 MD", command=self.select_generated_files, state="disabled"
        )
        self.btn_select_files.pack(side="left", padx=6)

    # ---------- 内部方法 ----------
    def log(self, msg: str):
        self.text_log.insert("end", msg + "\n")
        self.text_log.see("end")
        self.update_idletasks()

    def _add_files(self, paths):
        exts = (".txt",)
        current = set(self.listbox.get(0, "end"))
        added = 0
        for p in paths:
            f = Path(p)
            if f.is_file() and f.suffix.lower() in exts:
                if str(f) not in current:
                    self.selected_files.append(f)
                    self.listbox.insert("end", str(f))
                    current.add(str(f))
                    added += 1
        if self.selected_files:
            self.btn_convert.config(state="normal")
        self.label_status.config(text=f"已选择 {len(self.selected_files)} 个 TXT 文件（新增 {added} 个）")

    # ---------- 事件处理 ----------
    def on_drop(self, event):
        try:
            raw_paths = self.tk.splitlist(event.data)
        except Exception:
            raw_paths = [event.data]

        flat_files = []
        for p in raw_paths:
            pth = Path(p)
            if pth.is_dir():
                try:
                    for child in pth.iterdir():
                        if child.is_file() and child.suffix.lower() == ".txt":
                            flat_files.append(str(child))
                except Exception as e:
                    self.log(f"读取目录失败：{pth} -> {e}")
            else:
                flat_files.append(str(pth))
        self._add_files(flat_files)

    def select_files(self):
        files = filedialog.askopenfilenames(
            title="选择需要转换的 TXT 文件",
            filetypes=[
                ("文本文件", "*.txt"),
                ("全部文件", "*.*")
            ]
        )
        if not files:
            return
        self._add_files(files)

    def start_convert(self):
        if not self.selected_files:
            messagebox.showwarning("提示", "请先选择文件。")
            return

        total = len(self.selected_files)
        self.output_dirs.clear()
        self.generated_files.clear()
        self.progress["value"] = 0
        self.progress["maximum"] = total
        self.btn_select.config(state="disabled")
        self.btn_convert.config(state="disabled")
        self.btn_open_dirs.config(state="disabled")
        self.btn_select_files.config(state="disabled")
        self.label_status.config(text="正在转换中…")

        fmt_m = self.format_mode.get()

        def progress_cb():
            self.progress["value"] += 1
            self.update_idletasks()
            if self.progress["value"] >= self.progress["maximum"]:
                self.label_status.config(text="全部完成")
                self.btn_select.config(state="normal")
                self.btn_convert.config(state="normal")
                self.btn_open_dirs.config(state="normal")
                self.btn_select_files.config(state="normal")

                # 执行完成后动作
                mode = self.action_mode.get()
                if mode == 1:
                    self.log("完成后动作：仅打开输出目录")
                    self.open_output_dirs()
                elif mode == 2:
                    self.log("完成后动作：打开并多选本次生成的 MD 文件")
                    self.select_generated_files()

        def worker():
            for f in list(self.selected_files):
                try:
                    if f.suffix.lower() != ".txt":
                        self.log(f"跳过（不支持类型）：{f.name}")
                        progress_cb()
                        continue
                    
                    out_md = f.with_suffix(".md")
                    if out_md.exists():
                        self.log(f"跳过（已存在）：{out_md.name}")
                        progress_cb()
                        continue

                    # 读取与自动检测编码
                    content, encoding = read_text_with_encoding(f)
                    self.log(f"正在转换：{f.name} (检测到编码: {encoding})")

                    # 格式处理
                    md_content = convert_txt_to_md_content(content, fmt_m)

                    # 写入 MD 文件 (统一为 UTF-8 编码)
                    with open(out_md, 'w', encoding='utf-8') as f_out:
                        f_out.write(md_content)

                    if out_md.exists():
                        self.log(f"完成：{out_md.name}")
                        self.output_dirs.add(str(out_md.parent))
                        self.generated_files.append(str(out_md))
                    else:
                        self.log(f"失败（未成功生成 md）：{f.name}")
                except Exception as e:
                    self.log(f"失败：{f.name} -> {e}")
                finally:
                    progress_cb()

        threading.Thread(target=worker, daemon=True).start()

    # ---------- 动作方法 ----------
    def open_output_dirs(self):
        dirs = set(self.output_dirs)
        if not dirs:
            self.log("未记录到本次新生成的 MD 文件，退化为打开源文件所在目录。")
            for f in self.selected_files:
                try:
                    dirs.add(str(Path(f).parent))
                except Exception:
                    pass

        if not dirs:
            messagebox.showinfo("提示", "没有可打开的目录。")
            return

        opened = 0
        for d in list(dirs)[:10]:
            try:
                os.startfile(d)
                opened += 1
            except Exception as e:
                self.log(f"打开目录失败：{d} -> {e}")

        if opened == 0:
            messagebox.showwarning("提示", "尝试打开目录失败，请查看日志。")
        elif opened < len(dirs):
            self.log(f"提示：目录较多，仅打开前 {opened} 个。")

    def select_generated_files(self):
        if not self.generated_files:
            messagebox.showinfo("提示", "本次未生成新的 Markdown 文件。")
            return

        groups = {}
        for f in self.generated_files:
            p = Path(f)
            groups.setdefault(str(p.parent), []).append(p.name)

        self.log(f"准备打开并多选：{len(groups)} 个目录，共 {len(self.generated_files)} 个文件")

        for dir_path, file_names in groups.items():
            self.log(f"处理目录：{dir_path}（{len(file_names)} 个文件）")
            ok = False
            try:
                ok = select_in_explorer_via_com(dir_path, file_names)
            except Exception as e:
                self.log(f"COM 多选异常：{dir_path} -> {e}")

            if ok:
                self.log(f"✅ 已在资源管理器中多选：{dir_path}")
            else:
                first_md = str(Path(dir_path) / file_names[0])
                self.log(f"⚠️ 多选失败，退化为单选：{first_md}")
                try:
                    subprocess.Popen(["explorer", "/select,", first_md])
                except Exception as ee:
                    self.log(f"退化单选也失败：{first_md} -> {ee}")


def main():
    app = App()
    app.mainloop()


if __name__ == "__main__":
    main()
