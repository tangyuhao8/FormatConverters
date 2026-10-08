#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
FormatConverters Studio v5.0 — PowerPoint COM 转换器模块

通过 Microsoft PowerPoint COM 自动化：
1. 将 .pptx / .ppt / .pptm 文件导出为 PDF；
2. 一键导出 4K 超高清逐页 PNG 图片；
3. 一键生成每页均为 4K 无失真高清图片的演示文稿 (PicturePPT.pptx)。

支持智能挂接/分离逻辑（与 WordCOMConverter 保持一致的设计）：
- 优先挂接到用户已打开的 PowerPoint 实例；
- 若无已有实例，则启动新进程（Visible=True，PPT 需要可见以避免挂起）；
- 自动禁用宏脚本执行，确保文档安全性；
- 内置 OneDrive 文件重试机制：当文件尚未从云端完全下载时自动重试。

依赖：
- Windows 操作系统
- 已安装 Microsoft PowerPoint
- pip install pywin32 Pillow
"""

from __future__ import annotations

import argparse
import gc
import os
import struct
import sys
import time
from pathlib import Path
from typing import Callable, Optional, Sequence, Tuple

# PowerPoint / Office COM 常量与枚举
MSO_FALSE = 0
MSO_TRUE = -1
MSO_PICTURE_COMPRESS_FALSE = 0
PP_LAYOUT_BLANK = 12
PP_SAVE_AS_PDF = 32
PP_SAVE_AS_OPENXML_PRESENTATION = 24
MSO_AUTOMATION_SECURITY_FORCE_DISABLE = 3

SUPPORTED_PPT_EXTENSIONS = ('.pptx', '.pptm', '.ppt')


def png_dimensions(path: Path | str) -> Tuple[int, int]:
    """读取 PNG 文件的 IHDR 数据块，直接获取实际像素尺寸 (width, height)。

    不依赖第三方图像库，速度极快。
    """
    with open(path, "rb") as file:
        header = file.read(24)
    if len(header) < 24 or header[:8] != b"\x89PNG\r\n\x1a\n":
        raise RuntimeError(f"PowerPoint 未能正确导出 PNG：{path}")
    return struct.unpack(">II", header[16:24])


def make_png_opaque(path: Path | str) -> None:
    """消除整页导出图的 Alpha 通道，使用纯白色背景合成不透明 RGB。

    避免在特定版本的 PowerPoint 或再转换时因透明通道引起黑底或杂点。
    """
    try:
        from PIL import Image
    except ImportError:
        return

    try:
        with Image.open(path) as source:
            # 不重复重编码原本就是纯 RGB 且无透明信息的图片
            if source.mode == "RGB" and "transparency" not in source.info:
                return

            source.load()
            rgba = source.convert("RGBA")
            background = Image.new("RGBA", rgba.size, (255, 255, 255, 255))
            flattened = Image.alpha_composite(background, rgba).convert("RGB")
        flattened.save(path, "PNG", optimize=True)
    except Exception:
        pass


class PPTCOMConverter:
    """PowerPoint COM 自动化转换器，支持智能挂接/分离与 4K 高清导出。

    Attributes:
        _ppt: PowerPoint.Application COM 对象引用。
        _owned: 是否由本转换器创建了 PowerPoint 实例。
                True 表示我们启动的新实例（stop 时需关闭）；
                False 表示挂接到用户已有实例（stop 时仅释放引用）。
        _log: 日志输出回调函数。
    """

    def __init__(self, log_cb: Callable[[str], None] = print):
        """初始化转换器。

        Args:
            log_cb: 日志输出回调，接受一个字符串参数。
        """
        self._ppt = None
        self._owned = False
        self._old_security = None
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

            # 禁用宏自动执行，提升宏启用文档 (.pptm) 打开时的安全性
            try:
                self._old_security = self._ppt.AutomationSecurity
                self._ppt.AutomationSecurity = MSO_AUTOMATION_SECURITY_FORCE_DISABLE
            except Exception:
                self._old_security = None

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
        try:
            if getattr(self, '_ppt', None) is not None:
                # 恢复宏安全级别
                if getattr(self, '_old_security', None) is not None:
                    try:
                        self._ppt.AutomationSecurity = self._old_security
                    except Exception:
                        pass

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
                    self._log("  文件尚未完全从 OneDrive 下载，等待重试…")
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
                        presentation.Saved = MSO_TRUE
                        presentation.Close()
                    except Exception:
                        pass

        # 所有重试均失败
        if last_error is not None:
            raise last_error

    def convert_to_4k_picture_ppt(
        self,
        in_path: Path,
        out_dir: Path,
        pixel_width: int = 4000,
        keep_png: bool = True,
        max_retries: int = 2,
        cancel_event = None,
    ) -> Path:
        """将演示文稿逐页导出为 4K 高清图并生成无失真图片版 PPTX。

        流程：
        1. 以只读模式打开源 PPT；
        2. 导出逐页高清 PNG 图片，并移除透明通道；
        3. 创建新演示文稿，以原始幻灯片宽高插入无压缩全屏图片；
        4. 保存为 <stem>_PicturePPT.pptx。

        Args:
            in_path: 源演示文稿路径。
            out_dir: 输出目录（输出 PPTX 及 PNG 子文件夹将存放于此）。
            pixel_width: 导出图片像素宽度（默认 4000，高度按原稿比例自适应）。
            keep_png: 是否保留导出的 PNG 高清图片文件夹。
            max_retries: 打开文件遇到 OneDrive 异常时的重试次数。
            cancel_event: 取消事件对象（如 threading.Event）。

        Returns:
            生成的图片版 PPTX 文件路径。
        """
        in_path = Path(in_path).resolve()
        out_dir = Path(out_dir).resolve()
        image_dir = out_dir / "PNG"
        image_dir.mkdir(parents=True, exist_ok=True)
        # 清理旧的 Slide_*.png，防止重试或覆盖时残留多余旧页
        for old_png in image_dir.glob("Slide_*.png"):
            try:
                old_png.unlink()
            except Exception:
                pass

        src = None
        dst = None
        last_error = None
        output_pptx_created = False

        # 打开源演示文稿
        for attempt in range(max_retries + 1):
            try:
                if attempt > 0:
                    self._log(f"  第 {attempt + 1} 次重试打开源文件…")
                    time.sleep(1)

                src = self._ppt.Presentations.Open(
                    str(in_path),
                    ReadOnly=True,
                    WithWindow=False,
                )
                break
            except Exception as e:
                last_error = e
                err_msg = str(e)
                if "下载" in err_msg or "-2147352567" in err_msg:
                    self._log("  文件尚未完全从 OneDrive 下载，等待重试…")
                    time.sleep(2)
                else:
                    self._log(f"  打开演示文稿异常：{e}")

        if src is None:
            raise last_error or RuntimeError(f"无法打开源演示文稿：{in_path}")

        try:
            slide_width = float(src.PageSetup.SlideWidth)
            slide_height = float(src.PageSetup.SlideHeight)
            if slide_width <= 0 or slide_height <= 0:
                raise RuntimeError("幻灯片页面尺寸无效。")

            pixel_height = round(pixel_width * slide_height / slide_width)
            count = int(src.Slides.Count)
            if count == 0:
                raise RuntimeError("源演示文稿中没有任何幻灯片。")

            self._log(f"  幻灯片共 {count} 页，目标渲染尺寸：{pixel_width} × {pixel_height} px")

            # 新建目标 PPTX（优先后台无窗口创建，避免闪烁与抢占焦点）
            try:
                dst = self._ppt.Presentations.Add(MSO_FALSE)
            except Exception:
                dst = self._ppt.Presentations.Add(MSO_TRUE)

            while int(dst.Slides.Count) > 0:
                dst.Slides(1).Delete()
            dst.PageSetup.SlideWidth = slide_width
            dst.PageSetup.SlideHeight = slide_height

            for page in range(1, count + 1):
                if cancel_event is not None and cancel_event.is_set():
                    raise InterruptedError("用户已取消转换")

                png_path = image_dir / f"Slide_{page:03d}.png"
                src.Slides(page).Export(str(png_path), "PNG", pixel_width, pixel_height)
                if not png_path.is_file():
                    raise RuntimeError(f"第 {page} 页未能成功生成图片。")

                make_png_opaque(png_path)

                try:
                    actual_w, actual_h = png_dimensions(png_path)
                    if (actual_w, actual_h) != (pixel_width, pixel_height):
                        self._log(
                            f"  [提示] 第 {page} 页实际分辨率为 {actual_w}×{actual_h}，"
                            f"受 Office 版本限制与请求尺寸略有不同。"
                        )
                except Exception:
                    pass

                new_slide = dst.Slides.Add(page, PP_LAYOUT_BLANK)
                # Shapes.AddPicture2: 最后一个参数 0 (MSO_PICTURE_COMPRESS_FALSE) 禁止压缩图片
                new_slide.Shapes.AddPicture2(
                    str(png_path),
                    MSO_FALSE,
                    MSO_TRUE,
                    0,
                    0,
                    slide_width,
                    slide_height,
                    MSO_PICTURE_COMPRESS_FALSE,
                )

                if count <= 10 or page % 5 == 0 or page == count:
                    self._log(f"  [{page}/{count}] 已处理 Slide_{page:03d}.png")

            output_pptx = out_dir / f"{in_path.stem}_PicturePPT.pptx"
            dst.SaveAs(str(output_pptx), PP_SAVE_AS_OPENXML_PRESENTATION)
            if not output_pptx.is_file():
                raise RuntimeError(f"未能成功保存图片版 PPTX：{output_pptx}")
            output_pptx_created = True

            if not keep_png:
                import shutil
                shutil.rmtree(image_dir, ignore_errors=True)

            return output_pptx

        except Exception:
            # 异常或取消时清理半成品文件，避免留下损坏文件或孤儿图片
            if not output_pptx_created:
                import shutil
                shutil.rmtree(image_dir, ignore_errors=True)
                try:
                    if out_dir.exists() and not any(out_dir.iterdir()):
                        out_dir.rmdir()
                except Exception:
                    pass
            raise
        finally:
            if dst is not None:
                try:
                    dst.Saved = MSO_TRUE
                    dst.Close()
                except Exception:
                    pass
            if src is not None:
                try:
                    src.Saved = MSO_TRUE
                    src.Close()
                except Exception:
                    pass

    def export_4k_images(
        self,
        in_path: Path,
        out_dir: Path,
        pixel_width: int = 4000,
        max_retries: int = 2,
        cancel_event = None,
    ) -> Path:
        """将演示文稿逐页导出为 4K 高清 PNG 图片序列。

        Args:
            in_path: 源演示文稿路径。
            out_dir: 输出图片的目标文件夹。
            pixel_width: 导出图片像素宽度（默认 4000）。
            max_retries: 打开文件遇到 OneDrive 异常时的重试次数。
            cancel_event: 取消事件对象。

        Returns:
            存放导出图片的文件夹路径。
        """
        in_path = Path(in_path).resolve()
        out_dir = Path(out_dir).resolve()
        out_dir.mkdir(parents=True, exist_ok=True)
        # 清理旧的 Slide_*.png，防止重试或覆盖时残留多余旧页
        for old_png in out_dir.glob("Slide_*.png"):
            try:
                old_png.unlink()
            except Exception:
                pass

        src = None
        last_error = None

        for attempt in range(max_retries + 1):
            try:
                if attempt > 0:
                    self._log(f"  第 {attempt + 1} 次重试打开源文件…")
                    time.sleep(1)

                src = self._ppt.Presentations.Open(
                    str(in_path),
                    ReadOnly=True,
                    WithWindow=False,
                )
                break
            except Exception as e:
                last_error = e
                err_msg = str(e)
                if "下载" in err_msg or "-2147352567" in err_msg:
                    self._log("  文件尚未完全从 OneDrive 下载，等待重试…")
                    time.sleep(2)
                else:
                    self._log(f"  打开演示文稿异常：{e}")

        if src is None:
            raise last_error or RuntimeError(f"无法打开源演示文稿：{in_path}")

        try:
            slide_width = float(src.PageSetup.SlideWidth)
            slide_height = float(src.PageSetup.SlideHeight)
            if slide_width <= 0 or slide_height <= 0:
                raise RuntimeError("幻灯片页面尺寸无效。")

            pixel_height = round(pixel_width * slide_height / slide_width)
            count = int(src.Slides.Count)
            if count == 0:
                raise RuntimeError("源演示文稿中没有任何幻灯片。")

            self._log(f"  幻灯片共 {count} 页，目标渲染尺寸：{pixel_width} × {pixel_height} px")

            for page in range(1, count + 1):
                if cancel_event is not None and cancel_event.is_set():
                    raise InterruptedError("用户已取消转换")

                png_path = out_dir / f"Slide_{page:03d}.png"
                src.Slides(page).Export(str(png_path), "PNG", pixel_width, pixel_height)
                if not png_path.is_file():
                    raise RuntimeError(f"第 {page} 页未能成功生成图片。")

                make_png_opaque(png_path)

                try:
                    actual_w, actual_h = png_dimensions(png_path)
                    if (actual_w, actual_h) != (pixel_width, pixel_height):
                        self._log(
                            f"  [提示] 第 {page} 页实际分辨率为 {actual_w}×{actual_h}，"
                            f"受 Office 版本限制与请求尺寸略有不同。"
                        )
                except Exception:
                    pass

                if count <= 10 or page % 5 == 0 or page == count:
                    self._log(f"  [{page}/{count}] 已导出 Slide_{page:03d}.png")

            return out_dir

        except Exception:
            try:
                if out_dir.exists() and not any(out_dir.iterdir()):
                    out_dir.rmdir()
            except Exception:
                pass
            raise
        finally:
            if src is not None:
                try:
                    src.Saved = MSO_TRUE
                    src.Close()
                except Exception:
                    pass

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


def collect_ppt_files(paths: Sequence[str | Path]) -> list[Path]:
    """收集指定路径中的所有 PowerPoint 演示文稿文件（支持文件和目录递归扫描）。"""
    selected: list[Path] = []
    for item in paths:
        p = Path(item).expanduser().resolve()
        if p.is_dir():
            selected.extend(sorted(
                f for f in p.rglob('*')
                if f.is_file()
                and f.suffix.lower() in SUPPORTED_PPT_EXTENSIONS
                and not f.name.startswith('~$')
            ))
        elif p.is_file() and p.suffix.lower() in SUPPORTED_PPT_EXTENSIONS:
            if not p.name.startswith('~$'):
                selected.append(p)
    return list(dict.fromkeys(selected))


def main() -> int:
    """命令行直接运行入口，兼容 powerpoint_oneclick_4K 脚本调用。"""
    if hasattr(sys.stdout, "reconfigure"):
        try:
            sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass

    parser = argparse.ArgumentParser(description="PowerPoint 4K 高清图片与无失真图片版 PPT 转换器")
    parser.add_argument("paths", nargs="*", help="PPT/PPTX/PPTM 文件或目录路径")
    parser.add_argument("--width", type=int, default=4000, help="输出图片宽度像素（默认 4000）")
    parser.add_argument(
        "--format", choices=["pptx", "png", "both", "pdf"], default="both",
        help="转换目标格式：pptx（图片版PPT）、png（仅图片）、both（二者皆要，默认）、pdf（转PDF）",
    )
    parser.add_argument("--no-open-folder", action="store_true", help="完成后不自动打开输出目录")
    opts = parser.parse_args()

    if not (640 <= opts.width <= 8192):
        parser.error("--width 必须在 640~8192 之间（建议 3840 或 4000）。")

    files = collect_ppt_files(opts.paths)
    if not files:
        print("未指定或未找到支持的 PowerPoint 演示文稿文件。")
        return 0

    if sys.platform != "win32":
        print("此工具需要 Windows 操作系统以及桌面版 Microsoft PowerPoint。")
        return 1

    converter = PPTCOMConverter(log_cb=print)
    output_targets: list[Path] = []
    failures: list[Tuple[Path, str]] = []

    try:
        converter.start()
        for f in files:
            print(f"\n正在处理：{f.name} ...")
            try:
                if opts.format == "pdf":
                    out_pdf = f.with_suffix('.pdf')
                    converter.convert_one(f, out_pdf)
                    output_targets.append(out_pdf)
                elif opts.format == "png":
                    out_dir = f.parent / f"{f.stem}_4K_Images"
                    res = converter.export_4k_images(f, out_dir=out_dir, pixel_width=opts.width)
                    output_targets.append(res)
                else:
                    # 'pptx' or 'both'
                    out_dir = f.parent / f"{f.stem}_PicturePPT"
                    keep_png = (opts.format == "both")
                    res = converter.convert_to_4k_picture_ppt(
                        f, out_dir=out_dir, pixel_width=opts.width, keep_png=keep_png,
                    )
                    output_targets.append(res)
                print(f"[完成] {f.name}")
            except Exception as e:
                failures.append((f, str(e)))
                print(f"[失败] {f.name} -> {e}")
    finally:
        converter.stop()

    print(f"\n转换结束：成功 {len(output_targets)} 个；失败 {len(failures)} 个。")
    if len(output_targets) == 1 and not opts.no_open_folder:
        try:
            target = output_targets[0]
            open_path = target.parent if target.is_file() else target
            os.startfile(str(open_path))
        except OSError:
            pass

    return 1 if failures else 0


if __name__ == "__main__":
    sys.exit(main())
