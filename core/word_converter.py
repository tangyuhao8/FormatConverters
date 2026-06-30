#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
FormatConverters Studio v4.0 — Word COM 转换器模块

通过 Microsoft Word COM 自动化将 .docx / .doc / .txt 文件导出为 PDF。
支持智能挂接/分离逻辑：
- 优先挂接到用户已打开的 Word 实例（不会在转换结束后关闭用户的 Word）；
- 若无已有实例，则启动新的隐藏 Word 进程（转换结束后自动关闭）。

v4.0 新增：
- 单文件转换失败自动重试（最多 2 次）
- 转换前检查文档是否已被 Word 打开，避免冲突

依赖：
- Windows 操作系统
- 已安装 Microsoft Word
- pip install pywin32
"""

import time
from pathlib import Path
from typing import Callable


class WordCOMConverter:
    """Word COM 自动化转换器，支持智能挂接/分离。

    Attributes:
        _word: Word.Application COM 对象引用。
        _owned: 是否由本转换器创建了 Word 实例。
                True 表示我们启动的新实例（stop 时需关闭）；
                False 表示挂接到用户已有实例（stop 时仅释放引用）。
        _log: 日志回调函数。
    """

    def __init__(self, log_cb: Callable[[str], None]):
        """初始化转换器。

        Args:
            log_cb: 日志输出回调，接受一个字符串参数。
        """
        self._word = None
        self._owned = False
        self._log = log_cb

    def start(self) -> None:
        """在当前线程初始化 COM 并获取 Word 应用实例。

        优先通过 GetActiveObject 挂接到用户已运行的 Word 实例；
        若无活动实例，则通过 Dispatch 启动新的隐藏 Word 进程。

        Raises:
            Exception: 当无法启动或连接 Word 时抛出。
        """
        import pythoncom
        pythoncom.CoInitialize()

        try:
            # 第一优先级：挂接到用户已打开的 Word 实例
            self._word = self._try_get_active_object()

            if self._word is not None:
                self._owned = False
                self._log("已挂接到现有 Word 实例")
            else:
                # 第二优先级：启动新的隐藏 Word 进程
                from win32com.client import Dispatch
                self._word = Dispatch("Word.Application")
                self._word.Visible = False
                # wdAlertsNone = 0，屏蔽兼容性/保存等弹窗提示
                self._word.DisplayAlerts = 0
                self._owned = True
                self._log("已启动新 Word 实例（隐藏模式）")
        except Exception as e:
            self._log(f"启动 Word 失败：{e}")
            raise

    def stop(self) -> None:
        """释放 Word COM 对象，根据 _owned 决定是否关闭 Word。

        - 如果是我们创建的实例（_owned=True），调用 Quit() 关闭 Word；
        - 如果是挂接的实例（_owned=False），仅释放引用，用户的 Word 保持运行。

        无论成功与否，最终都会调用 CoUninitialize 释放 COM 资源。
        """
        import pythoncom
        try:
            if self._word is not None:
                if self._owned:
                    try:
                        self._word.Quit()
                    except Exception:
                        pass
                    self._log("已关闭 Word")
                else:
                    self._log("已断开与 Word 的连接（用户 Word 保持运行）")
                self._word = None
        finally:
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass

    def convert_one(self, in_path: Path, out_pdf: Path,
                    max_retries: int = 2) -> None:
        """将单个文档导出为 PDF，内置自动重试机制。

        支持 .docx、.doc、.txt 格式（Word 可自动识别 txt）。
        使用最小参数集调用 ExportAsFixedFormat，避免旧版 Word 常量兼容问题。

        v4.0 新增：
        - 转换前检查文档是否已在 Word 中打开（避免 COM 冲突）
        - 失败后自动重试，最多 max_retries 次，每次间隔 1 秒

        Args:
            in_path: 输入文档的路径。
            out_pdf: 输出 PDF 的目标路径。
            max_retries: 最大重试次数（默认 2 次）。

        Raises:
            Exception: 当所有重试均失败后抛出最后一次的异常。
        """
        # 检查文档是否已被 Word 打开
        self._close_if_already_open(in_path)

        last_error = None
        for attempt in range(max_retries + 1):
            doc = None
            try:
                if attempt > 0:
                    self._log(f"  第 {attempt + 1} 次重试…")
                    time.sleep(1)

                # ReadOnly=True 更稳定；ConfirmConversions=False 避免格式确认弹窗
                doc = self._word.Documents.Open(
                    FileName=str(in_path),
                    ReadOnly=True,
                    ConfirmConversions=False,
                )
                # 最小参数集：仅指定输出路径和格式
                # wdExportFormatPDF = 17
                doc.ExportAsFixedFormat(
                    OutputFileName=str(out_pdf),
                    ExportFormat=17,
                    OpenAfterExport=False,
                )
                return  # 成功，直接返回
            except Exception as e:
                last_error = e
                if doc is not None:
                    try:
                        doc.Close(False)
                    except Exception:
                        pass
                    doc = None
            finally:
                if doc is not None:
                    # SaveChanges=False（0），不保存对只读文档的更改
                    try:
                        doc.Close(False)
                    except Exception:
                        pass

        # 所有重试均失败
        if last_error is not None:
            raise last_error

    # ---- 内部辅助方法 ----

    def _close_if_already_open(self, file_path: Path) -> None:
        """如果文档已在 Word 中打开，先关闭它以避免 COM 冲突。"""
        if self._word is None:
            return
        try:
            abs_path = str(file_path.resolve()).lower()
            for i in range(self._word.Documents.Count, 0, -1):
                try:
                    doc = self._word.Documents.Item(i)
                    if doc.FullName.lower() == abs_path:
                        doc.Close(False)
                        self._log(f"  已关闭 Word 中已打开的文档：{file_path.name}")
                        return
                except Exception:
                    continue
        except Exception:
            pass  # Documents 集合为空或无法访问时静默忽略

    @staticmethod
    def _try_get_active_object():
        """尝试获取已运行的 Word.Application 实例。

        Returns:
            Word.Application COM 对象，或 None（若无活动实例）。
        """
        try:
            import win32com.client
            return win32com.client.GetActiveObject("Word.Application")
        except Exception:
            return None
