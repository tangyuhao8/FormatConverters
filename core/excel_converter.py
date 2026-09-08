#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
FormatConverters Studio v4.0 — Excel COM 转换器模块

通过 Microsoft Excel COM 自动化将 .xlsx / .xls 文件导出为 PDF。
支持智能挂接/分离逻辑：
- 优先挂接到用户已打开的 Excel 实例（不影响用户正在编辑的工作簿）；
- 若无已有实例，则启动新的隐藏 Excel 进程（转换结束后自动关闭）。

v4.0 新增：
- 单文件转换失败自动重试（最多 2 次）

依赖：
- Windows 操作系统
- 已安装 Microsoft Excel
- pip install pywin32
"""

import time
from pathlib import Path
from typing import Callable, Optional


class ExcelCOMConverter:
    """Excel COM 自动化转换器，支持智能挂接/分离。

    Attributes:
        _excel: Excel.Application COM 对象引用。
        _owned: 是否由本转换器创建了 Excel 实例。
        _log: 日志回调函数。
    """

    def __init__(self, log_cb: Callable[[str], None]):
        """初始化转换器。

        Args:
            log_cb: 日志输出回调，接受一个字符串参数。
        """
        self._excel = None
        self._owned = False
        self._log = log_cb

    def start(self) -> None:
        """在当前线程初始化 COM 并获取 Excel 应用实例。

        优先通过 GetActiveObject 挂接到用户已运行的 Excel 实例；
        若无活动实例，则通过 Dispatch 启动新的隐藏 Excel 进程。
        """
        import pythoncom
        pythoncom.CoInitialize()

        try:
            # 第一优先级：挂接到用户已打开的 Excel 实例
            self._excel = self._try_get_active_object()

            if self._excel is not None:
                self._owned = False
                self._log("已挂接到现有 Excel 实例")
            else:
                # 第二优先级：启动新的隐藏 Excel 进程
                from win32com.client import Dispatch
                self._excel = Dispatch("Excel.Application")
                self._owned = True
                self._excel.Visible = False
                self._excel.DisplayAlerts = False
                self._excel.EnableEvents = False
                self._excel.ScreenUpdating = False
                self._log("已启动新 Excel 实例（隐藏模式）")
        except Exception as e:
            self._log(f"启动 Excel 失败：{e}")
            if self._owned and self._excel is not None:
                try:
                    self._excel.Quit()
                except Exception:
                    pass
                self._excel = None
            raise

    def stop(self) -> None:
        """释放 Excel COM 对象，根据 _owned 决定是否关闭 Excel。"""
        import pythoncom
        import gc
        try:
            if getattr(self, '_excel', None) is not None:
                if self._owned:
                    try:
                        self._excel.Quit()
                    except Exception:
                        pass
                    self._log("已关闭 Excel")
                else:
                    self._log("已断开与 Excel 的连接（用户 Excel 保持运行）")
        finally:
            if hasattr(self, '_excel'):
                try:
                    del self._excel
                except AttributeError:
                    pass
            self._excel = None
            gc.collect()
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass

    def convert_one(self, in_path: Path, out_pdf: Path,
                    max_retries: int = 2) -> None:
        """将单个 Excel 工作簿 (.xlsx/.xls) 导出为 PDF，内置自动重试机制。

        v4.0 新增：失败后自动重试，最多 max_retries 次，每次间隔 1 秒。

        Args:
            in_path: 输入工作簿的路径。
            out_pdf: 输出 PDF 的目标路径。
            max_retries: 最大重试次数（默认 2 次）。

        Raises:
            Exception: 当所有重试均失败后抛出最后一次的异常。
        """
        # xlTypePDF = 0
        XL_TYPE_PDF = 0

        last_error = None
        for attempt in range(max_retries + 1):
            wb = None
            try:
                if attempt > 0:
                    self._log(f"  第 {attempt + 1} 次重试…")
                    time.sleep(1)

                # ReadOnly=True，UpdateLinks=0 避免弹窗提示更新链接
                wb = self._excel.Workbooks.Open(
                    Filename=str(in_path),
                    ReadOnly=True,
                    UpdateLinks=0,
                )

                # ExportAsFixedFormat(Type=0, Filename=...)
                wb.ExportAsFixedFormat(
                    Type=XL_TYPE_PDF,
                    Filename=str(out_pdf),
                    Quality=0,  # xlQualityStandard = 0
                    IncludeDocProperties=True,
                    IgnorePrintAreas=True,
                    OpenAfterPublish=False,
                )
                return  # 成功，直接返回
            except Exception as e:
                last_error = e
                if wb is not None:
                    try:
                        wb.Close(False)
                    except Exception:
                        pass
                    wb = None
            finally:
                if wb is not None:
                    # SaveChanges=False，不保存修改
                    try:
                        wb.Close(False)
                    except Exception:
                        pass

        # 所有重试均失败
        if last_error is not None:
            raise last_error

    @staticmethod
    def _try_get_active_object() -> Optional[object]:
        """尝试获取已运行的 Excel.Application 实例。"""
        try:
            import win32com.client
            return win32com.client.GetActiveObject("Excel.Application")
        except Exception:
            return None
