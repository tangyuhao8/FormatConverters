#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
FormatConverters Studio v2.0 — PowerPoint COM 转换器模块

通过 Microsoft PowerPoint COM 自动化将 .pptx / .ppt 文件导出为 PDF。
支持智能挂接/分离逻辑（与 WordCOMConverter 保持一致的设计）：
- 优先挂接到用户已打开的 PowerPoint 实例；
- 若无已有实例，则启动新进程（Visible=True，PPT 需要可见以避免挂起）。

内置 OneDrive 文件重试机制：当文件尚未从云端完全下载时自动重试。

依赖：
- Windows 操作系统
- 已安装 Microsoft PowerPoint
- pip install pywin32
"""

import time
from pathlib import Path
from typing import Callable


class PPTCOMConverter:
    """PowerPoint COM 自动化转换器，支持智能挂接/分离。

    Attributes:
        _ppt: PowerPoint.Application COM 对象引用。
        _owned: 是否由本转换器创建了 PowerPoint 实例。
                True 表示我们启动的新实例（stop 时需关闭）；
                False 表示挂接到用户已有实例（stop 时仅释放引用）。
        _log: 日志回调函数。
    """

    def __init__(self, log_cb: Callable[[str], None]):
        """初始化转换器。

        Args:
            log_cb: 日志输出回调，接受一个字符串参数。
        """
        self._ppt = None
        self._owned = False
        self._log = log_cb

    def start(self) -> None:
        """在当前线程初始化 COM 并获取 PowerPoint 应用实例。

        优先通过 GetActiveObject 挂接到用户已运行的 PowerPoint 实例；
        若无活动实例，则通过 Dispatch 启动新进程。

        注意：PowerPoint 必须设置 Visible=True（值为 1），
        否则在后台模式下可能会挂起或导致转换失败。

        Raises:
            Exception: 当无法启动或连接 PowerPoint 时抛出。
        """
        import pythoncom
        pythoncom.CoInitialize()

        try:
            # 第一优先级：挂接到用户已打开的 PowerPoint 实例
            self._ppt = self._try_get_active_object()

            if self._ppt is not None:
                self._owned = False
                self._log("已挂接到现有 PowerPoint 实例")
            else:
                # 第二优先级：启动新的 PowerPoint 进程
                from win32com.client import Dispatch
                self._ppt = Dispatch("PowerPoint.Application")
                self._owned = True
                # PPT 必须 Visible=True 以避免后台挂起
                self._ppt.Visible = 1
                try:
                    # ppWindowMinimized = 2，避免抢占焦点
                    self._ppt.WindowState = 2
                except Exception:
                    pass
                self._log("已启动新 PowerPoint 实例（最小化窗口，避免抢占焦点）")
        except Exception as e:
            self._log(f"启动 PowerPoint 失败：{e}")
            if self._owned and self._ppt is not None:
                try:
                    self._ppt.Quit()
                except Exception:
                    pass
                self._ppt = None
            raise

    def stop(self) -> None:
        """释放 PowerPoint COM 对象，根据 _owned 决定是否关闭 PowerPoint。

        - 如果是我们创建的实例（_owned=True），调用 Quit() 关闭 PowerPoint；
        - 如果是挂接的实例（_owned=False），仅释放引用，用户的 PowerPoint 保持运行。

        无论成功与否，最终都会调用 CoUninitialize 释放 COM 资源。
        """
        import pythoncom
        import gc
        try:
            if getattr(self, '_ppt', None) is not None:
                if self._owned:
                    try:
                        self._ppt.Quit()
                    except Exception:
                        pass
                    self._log("已关闭 PowerPoint")
                else:
                    self._log("已断开与 PowerPoint 的连接（用户 PowerPoint 保持运行）")
        finally:
            if hasattr(self, '_ppt'):
                try:
                    del self._ppt
                except AttributeError:
                    pass
            self._ppt = None
            gc.collect()
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass

    def convert_one(self, in_path: Path, out_pdf: Path,
                    max_retries: int = 2) -> None:
        """将单个演示文稿导出为 PDF，内置自动重试与 OneDrive 处理机制。

        对于 OneDrive 同步目录中的文件，当文件尚未完全从云端下载时，
        PowerPoint 可能会报告下载相关错误。此方法会自动重试。

        Args:
            in_path: 输入演示文稿的路径（.pptx 或 .ppt）。
            out_pdf: 输出 PDF 的目标路径。
            max_retries: 最大重试次数（默认 2 次）。

        Raises:
            Exception: 当所有重试均失败后抛出最后一次的异常。
        """
        # ppSaveAsPDF = 32
        PP_SAVE_AS_PDF = 32

        last_error = None
        for attempt in range(max_retries + 1):
            presentation = None
            try:
                if attempt > 0:
                    self._log(f"  第 {attempt + 1} 次重试…")
                    time.sleep(1)

                # ReadOnly=True 更稳定；WithWindow=False 避免打开演示文稿窗口
                presentation = self._ppt.Presentations.Open(
                    str(in_path),
                    ReadOnly=True,
                    WithWindow=False,
                )

                presentation.SaveAs(str(out_pdf), PP_SAVE_AS_PDF)
                return  # 转换成功，直接返回

            except Exception as e:
                last_error = e
                error_msg = str(e)
                # 检查是否为 OneDrive 下载未完成的错误
                if "下载" in error_msg or "-2147352567" in error_msg:
                    self._log(f"  文件尚未完全从 OneDrive 下载，等待重试…")
                    time.sleep(2)
                else:
                    self._log(f"  转换遇到异常：{e}")
                if presentation is not None:
                    try:
                        presentation.Close()
                    except Exception:
                        pass
                    presentation = None
            finally:
                if presentation is not None:
                    try:
                        presentation.Close()
                    except Exception:
                        pass

        # 所有重试均失败
        if last_error is not None:
            raise last_error

    # ---- 内部辅助方法 ----

    @staticmethod
    def _try_get_active_object():
        """尝试获取已运行的 PowerPoint.Application 实例。

        Returns:
            PowerPoint.Application COM 对象，或 None（若无活动实例）。
        """
        try:
            import win32com.client
            return win32com.client.GetActiveObject("PowerPoint.Application")
        except Exception:
            return None
