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
# pip install tkinterdnd2
DND_AVAILABLE = False
try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
    DND_AVAILABLE = True
except Exception:
    DND_AVAILABLE = False


# ============ Shell COM：打开资源管理器并多选 ============
def select_in_explorer_via_com(dir_path: str, file_names: list) -> bool:
    """
    用 Shell.Application COM 打开/附着到资源管理器窗口，并在其中多选若干文件。
    - 优先附着 to 已打开窗口（大小写不敏感地比较真实路径）；
    - 未找到再新开窗口并等待出现；
    - 对中文/空格/括号/OneDrive 路径友好。
    成功多选 >=1 个文件返回 True。
    """
    import pythoncom
    from win32com.client import Dispatch

    target = os.path.normcase(dir_path)  # 大小写不敏感匹配
    pythoncom.CoInitialize()
    try:
        shell = Dispatch("Shell.Application")

        # 先尝试命中已打开窗口
        win = None
        try:
            for _ in range(10):  # 快速探测 1 秒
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

        # 没命中则打开新窗口并等待出现
        if not win:
            shell.Explore(dir_path)
            for _ in range(60):  # 最长等待 6 秒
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

        # 逐个多选（1 = SVSI_SELECT，可累加选择）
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


# ============ Word COM 转换器 ============
# 仅在 Windows + 已安装 Microsoft Word 的环境可用
# 需要: pip install pywin32
class WordCOMConverter:
    def __init__(self, log_cb):
        self._word = None
        self._log = log_cb

    def start(self):
        """在当前线程初始化 COM，并启动 Word 应用（隐藏）。"""
        import pythoncom
        pythoncom.CoInitialize()
        try:
            from win32com.client import Dispatch
            self._word = Dispatch("Word.Application")
            self._word.Visible = False
            # 0 = wdAlertsNone，屏蔽兼容性/保存等提示
            self._word.DisplayAlerts = 0
            self._log("已启动 Word（隐藏模式）。")
        except Exception as e:
            self._log(f"启动 Word 失败：{e}")
            raise

    def stop(self):
        """关闭 Word 并释放 COM。"""
        import pythoncom
        try:
            if self._word is not None:
                try:
                    self._word.Quit()
                except Exception:
                    pass
                self._word = None
                self._log("已关闭 Word。")
        finally:
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass

    def convert_one(self, in_path: Path, out_pdf: Path):
        """
        使用 Word 将文档导出为 PDF；支持 .docx / .doc / .txt（Word 会自动识别 txt）。
        采用最小参数集，避免旧版本常量不兼容问题。
        """
        doc = None
        try:
            # ReadOnly=True 稳定；ConfirmConversions=False 避免弹窗
            doc = self._word.Documents.Open(
                FileName=str(in_path),
                ReadOnly=True,
                ConfirmConversions=False
            )
            # 最小参数集：仅指定输出和格式（17 = wdExportFormatPDF）
            doc.ExportAsFixedFormat(
                OutputFileName=str(out_pdf),
                ExportFormat=17,          # PDF
                OpenAfterExport=False
            )
        finally:
            if doc is not None:
                # 0 = 不保存更改
                doc.Close(False)


# ============ GUI ============

BaseTk = TkinterDnD.Tk if DND_AVAILABLE else tk.Tk

class App(BaseTk):
    def __init__(self):
        super().__init__()
        self.title("批量转 PDF（Word COM）")
        self.geometry("920x640")
        self.resizable(True, True)

        self.selected_files = []
        self.output_dirs = set()      # 本次生成 PDF 的目录（仅记录“新生成”的）
        self.generated_pdfs = []      # 本次新生成的 PDF 完整路径

        # 完成后动作（互斥：1=仅打开目录；2=打开并多选，默认 2）
        self.action_mode = tk.IntVar(value=2)

        # 顶部区域
        frm_top = ttk.Frame(self)
        frm_top.pack(fill="x", padx=12, pady=10)

        self.btn_select = ttk.Button(frm_top, text="选择文件（可多选）", command=self.select_files)
        self.btn_select.pack(side="left")

        self.btn_convert = ttk.Button(frm_top, text="开始转换", command=self.start_convert, state="disabled")
        self.btn_convert.pack(side="left", padx=8)

        # 互斥单选
        self.rb_open = ttk.Radiobutton(
            frm_top, text="完成后仅打开所在文件夹",
            variable=self.action_mode, value=1
        )
        self.rb_open.pack(side="left", padx=(8,0))

        self.rb_select = ttk.Radiobutton(
            frm_top, text="完成后按文件夹打开并多选本次生成的全部 PDF（默认）",
            variable=self.action_mode, value=2
        )
        self.rb_select.pack(side="left", padx=(8,0))

        dnd_hint = "已启用拖拽：可把文件或文件夹拖入" if DND_AVAILABLE else "拖拽未启用（pip install tkinterdnd2 可启用）"
        self.label_status = ttk.Label(frm_top, text=f"准备就绪｜{dnd_hint}｜需 Windows + 安装 Word")
        self.label_status.pack(side="left", padx=12)

        # 中部：列表 + 滚动条
        frm_mid = ttk.Frame(self)
        frm_mid.pack(fill="both", expand=True, padx=12, pady=(0,8))

        self.listbox = tk.Listbox(frm_mid, selectmode=tk.EXTENDED)
        self.listbox.pack(side="left", fill="both", expand=True)

        scrollbar = ttk.Scrollbar(frm_mid, orient="vertical", command=self.listbox.yview)
        scrollbar.pack(side="right", fill="y")
        self.listbox.config(yscrollcommand=scrollbar.set)

        if DND_AVAILABLE:
            # 支持将“文件 或 文件夹”拖到列表框或窗口空白处
            self.listbox.drop_target_register(DND_FILES)
            self.listbox.dnd_bind("<<Drop>>", self.on_drop)
            self.drop_target_register(DND_FILES)
            self.dnd_bind("<<Drop>>", self.on_drop)

        # 日志窗口
        frm_log = ttk.LabelFrame(self, text="日志")
        frm_log.pack(fill="both", expand=False, padx=12, pady=(0,12))
        self.text_log = tk.Text(frm_log, height=12)
        self.text_log.pack(fill="both", expand=True)

        # 底部：进度条 & 操作按钮
        frm_bottom = ttk.Frame(self)
        frm_bottom.pack(fill="x", padx=12, pady=(0,12))

        self.progress = ttk.Progressbar(frm_bottom, orient="horizontal", mode="determinate")
        self.progress.pack(side="left", fill="x", expand=True)

        self.btn_open_dirs = ttk.Button(frm_bottom, text="打开输出目录", command=self.open_output_dirs, state="disabled")
        self.btn_open_dirs.pack(side="left", padx=6)

        self.btn_select_pdfs = ttk.Button(
            frm_bottom, text="按文件夹打开并多选本次 PDF", command=self.select_generated_pdfs, state="disabled"
        )
        self.btn_select_pdfs.pack(side="left", padx=6)

    # ---------- 工具方法 ----------
    def log(self, msg: str):
        self.text_log.insert("end", msg + "\n")
        self.text_log.see("end")
        self.update_idletasks()

    def _add_files(self, paths):
        """规范化并去重；只收 docx/doc/txt。"""
        exts = (".docx", ".doc", ".txt")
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
        self.label_status.config(text=f"已选择 {len(self.selected_files)} 个文件（新增 {added} 个）")

    # ---------- 事件 ----------
    def on_drop(self, event):
        # event.data 可能包含空格与花括号，使用 Tcl splitlist 解析
        try:
            raw_paths = self.tk.splitlist(event.data)
        except Exception:
            raw_paths = [event.data]

        # 拖入目录：只筛选首层 doc/docx/txt；拖入文件：直接收
        flat_files = []
        allowed_exts = (".docx", ".doc", ".txt")
        for p in raw_paths:
            pth = Path(p)
            if pth.is_dir():
                try:
                    for child in pth.iterdir():
                        if child.is_file() and child.suffix.lower() in allowed_exts:
                            flat_files.append(str(child))
                except Exception as e:
                    self.log(f"读取目录失败：{pth} -> {e}")
            else:
                flat_files.append(str(pth))
        self._add_files(flat_files)

    def select_files(self):
        files = filedialog.askopenfilenames(
            title="选择需要转换的文件",
            filetypes=[
                ("Word & 文本", "*.docx *.doc *.txt"),
                ("Word 文档", "*.docx *.doc"),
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
        self.generated_pdfs.clear()
        self.progress["value"] = 0
        self.progress["maximum"] = total
        self.btn_select.config(state="disabled")
        self.btn_convert.config(state="disabled")
        self.btn_open_dirs.config(state="disabled")
        self.btn_select_pdfs.config(state="disabled")
        self.label_status.config(text="正在转换中…")

        def progress_cb():
            self.progress["value"] += 1
            self.update_idletasks()
            # 全部完成
            if self.progress["value"] >= self.progress["maximum"]:
                self.label_status.config(text="全部完成")
                self.btn_select.config(state="normal")
                self.btn_convert.config(state="normal")
                self.btn_open_dirs.config(state="normal")
                self.btn_select_pdfs.config(state="normal")

                # 按互斥单选执行完成后的动作
                mode = self.action_mode.get()
                if mode == 1:
                    self.log("完成后动作：仅打开输出目录")
                    self.open_output_dirs()
                elif mode == 2:
                    self.log("完成后动作：打开并多选本次生成的 PDF")
                    self.select_generated_pdfs()

        def worker():
            # ⚠️ COM 必须在工作线程内初始化与释放
            converter = WordCOMConverter(self.log)
            try:
                converter.start()
                for f in list(self.selected_files):
                    try:
                        ext = f.suffix.lower()
                        if ext not in (".docx", ".doc", ".txt"):
                            self.log(f"跳过（不支持类型）：{f.name}")
                            progress_cb()
                            continue
                        out_pdf = f.with_suffix(".pdf")
                        if out_pdf.exists():
                            self.log(f"跳过（已存在）：{out_pdf}")
                            progress_cb()
                            continue
                        converter.convert_one(f, out_pdf)
                        if out_pdf.exists():
                            self.log(f"完成：{out_pdf}")
                            self.output_dirs.add(str(out_pdf.parent))
                            self.generated_pdfs.append(str(out_pdf))
                        else:
                            self.log(f"失败（未生成 PDF）：{f.name}")
                    except Exception as e:
                        self.log(f"失败：{f.name} -> {e}")
                    finally:
                        progress_cb()
            finally:
                converter.stop()

        threading.Thread(target=worker, daemon=True).start()

    # ---------- 扩展动作 ----------
    def open_output_dirs(self):
        """
        打开输出目录按钮的行为：
        - 若本次有“新生成”的 PDF，则打开这些 PDF 的目录（去重，最多 10 个）；
        - 否则（全部是已存在 PDF 或本次没生成），退化为打开“本次选择的源文件”的父目录（去重，最多 10 个）。
        """
        # 优先用真正生成的 PDF 目录
        dirs = set(self.output_dirs)

        # 如果没有新生成的 PDF，则退化为源文件目录
        if not dirs:
            self.log("未记录到本次新生成的 PDF，退化为打开源文件所在目录。")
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
                os.startfile(d)  # Windows 下打开文件夹
                opened += 1
            except Exception as e:
                self.log(f"打开目录失败：{d} -> {e}")

        if opened == 0:
            messagebox.showwarning("提示", "尝试打开目录失败，请查看日志。")
        elif opened < len(dirs):
            self.log(f"提示：目录较多，仅打开前 {opened} 个。")

    def select_generated_pdfs(self):
        """
        ✅ 按“父目录”分组，一次只打开一个资源管理器窗口，
        并在该窗口中多选该目录里本次生成的全部 PDF（Shell COM，无 PowerShell）。
        同时针对 OneDrive 或网络路径做较好的兼容与延时探测。
        """
        if not self.generated_pdfs:
            messagebox.showinfo("提示", "本次未生成新的 PDF。")
            return

        # 1) 分组：dir -> [file1, file2, ...]
        groups = {}
        for f in self.generated_pdfs:
            p = Path(f)
            groups.setdefault(str(p.parent), []).append(p.name)

        self.log(f"准备打开并多选：{len(groups)} 个目录，共 {len(self.generated_pdfs)} 个文件")

        # 2) 逐目录处理：先尝试 COM 多选，失败再降级单选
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
                # 退化：至少选中第一个
                first_pdf = str(Path(dir_path) / file_names[0])
                self.log(f"⚠️ 多选失败，退化为单选：{first_pdf}")
                try:
                    subprocess.Popen(["explorer", "/select,", first_pdf])
                except Exception as ee:
                    self.log(f"退化单选也失败：{first_pdf} -> {ee}")


def main():
    app = App()
    app.mainloop()


if __name__ == "__main__":
    main()
