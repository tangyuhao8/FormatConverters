# -*- coding: utf-8 -*-
"""
Windows + Microsoft PowerPoint + pywin32 + Pillow

双击同目录的一键转换.bat，或将一个/多个 PPTX 拖到 .bat 上。
转换为逐页高清 PNG + 每页一张 PNG 的图片 PPTX。

说明：不修改原稿；不保留动画；使用本机 PowerPoint 做幻灯片渲染。
"""

import argparse
import os
import struct
import sys
import traceback
from datetime import datetime
from pathlib import Path

# PowerPoint / Office COM 枚举数值
MSO_FALSE = 0
MSO_TRUE = -1
MSO_PICTURE_COMPRESS_FALSE = 0
PP_LAYOUT_BLANK = 12
PP_SAVE_AS_OPENXML_PRESENTATION = 24
MSO_AUTOMATION_SECURITY_FORCE_DISABLE = 3

SUPPORTED = {".pptx", ".pptm", ".ppt"}


def select_files():
    """当未传入文件名时，在桌面弹出文件选择框。"""
    try:
        import tkinter as tk
        from tkinter import filedialog

        root = tk.Tk()
        root.withdraw()
        root.attributes("-topmost", True)
        selection = filedialog.askopenfilenames(
            parent=root,
            title="选择要转换成高清图片版的 PowerPoint（可多选）",
            filetypes=[
                ("PowerPoint 文件", "*.pptx *.pptm *.ppt"),
                ("所有文件", "*.*"),
            ],
        )
        root.destroy()
        return [Path(s) for s in selection]
    except Exception as exc:
        raise RuntimeError("无法弹出选择文件窗口；请将 PPTX 拖到 BAT 文件上运行。") from exc


def collect_files(args):
    """允许传入多个 PPT；也允许传入包含 PPT 的目录。"""
    if not args:
        return select_files()

    selected = []
    for value in args:
        item = Path(value).expanduser().resolve()
        if item.is_dir():
            selected.extend(sorted(
                p for p in item.iterdir()
                if p.is_file()
                and p.suffix.lower() in SUPPORTED
                and not p.name.startswith("~$")
            ))
        elif item.is_file() and item.suffix.lower() in SUPPORTED:
            selected.append(item)
        else:
            print(f"[跳过] 文件不存在或格式不支持：{item}")

    return list(dict.fromkeys(selected))


def png_dimensions(path):
    """直接检查 PNG IHDR，确认实际分辨率（不依赖文件扩展名）。"""
    with open(path, "rb") as file:
        header = file.read(24)
    if len(header) < 24 or header[:8] != b"\x89PNG\r\n\x1a\n":
        raise RuntimeError(f"PowerPoint 未能正确导出 PNG：{path}")
    return struct.unpack(">II", header[16:24])


def make_png_opaque(path):
    """消除整页导出图的 Alpha 通道，减少后续 PDF 再合成透明度的机会。"""
    from PIL import Image

    with Image.open(path) as source:
        # 不重复编码原本已经是 RGB、无透明通道的 PNG
        if source.mode == "RGB" and "transparency" not in source.info:
            return

        source.load()
        rgba = source.convert("RGBA")
        background = Image.new("RGBA", rgba.size, (255, 255, 255, 255))
        flattened = Image.alpha_composite(background, rgba).convert("RGB")
    flattened.save(path, "PNG", optimize=True)


def convert_one(ppt_app, source_path, pixel_width):
    """调用本机 PowerPoint，生成图片和图片版 PPTX。"""
    source_path = Path(source_path).resolve()
    output_dir = source_path.parent / (
        f"{source_path.stem}_PicturePPT_{datetime.now():%Y%m%d_%H%M%S_%f}"
    )
    image_dir = output_dir / "PNG"
    image_dir.mkdir(parents=True, exist_ok=False)

    src = None
    dst = None
    try:
        # ReadOnly=True, Untitled=False, WithWindow=False
        src = ppt_app.Presentations.Open(str(source_path), MSO_TRUE, MSO_FALSE, MSO_FALSE)
        slide_width = float(src.PageSetup.SlideWidth)
        slide_height = float(src.PageSetup.SlideHeight)
        if slide_width <= 0 or slide_height <= 0:
            raise RuntimeError("幻灯片宽高无效。")

        pixel_height = round(pixel_width * slide_height / slide_width)
        count = int(src.Slides.Count)
        if count == 0:
            raise RuntimeError("原文件没有幻灯片。")

        print(f"\n文件：{source_path.name}", flush=True)
        print(f"页数：{count}；目标尺寸：{pixel_width} × {pixel_height} px", flush=True)
        print(f"输出：{output_dir}", flush=True)

        # 新建一个全新的、等尺寸的 PPT
        dst = ppt_app.Presentations.Add(MSO_TRUE)
        while int(dst.Slides.Count) > 0:
            dst.Slides(1).Delete()
        dst.PageSetup.SlideWidth = slide_width
        dst.PageSetup.SlideHeight = slide_height

        for page in range(1, count + 1):
            png_path = image_dir / f"Slide_{page:03d}.png"
            src.Slides(page).Export(str(png_path), "PNG", pixel_width, pixel_height)
            if not png_path.is_file():
                raise RuntimeError(f"第 {page} 页未生成图片。")

            # 注意：这一步只能移除导出后仍存在的 Alpha，
            # 若 PowerPoint 在渲染前已把透明效果弄坏，它无法自动修复。
            make_png_opaque(png_path)
            actual_w, actual_h = png_dimensions(png_path)
            if (actual_w, actual_h) != (pixel_width, pixel_height):
                print(
                    f"[提示] 第 {page} 页实际分辨率为 {actual_w}×{actual_h}，"
                    f"与请求的 {pixel_width}×{pixel_height} 不同，可能受 PowerPoint 版本限制。",
                    flush=True,
                )

            new_slide = dst.Slides.Add(page, PP_LAYOUT_BLANK)
            # AddPicture2(FileName, LinkToFile, SaveWithDocument,
            #             Left, Top, Width, Height, compress)
            # 参数 0 表示“不压缩插入图像”。
            new_slide.Shapes.AddPicture2(
                str(png_path),
                MSO_FALSE, MSO_TRUE,
                0, 0, slide_width, slide_height,
                MSO_PICTURE_COMPRESS_FALSE,
            )
            print(f"[{page}/{count}] 完成 Slide_{page:03d}.png", flush=True)

        output_pptx = output_dir / "PicturePPT_HQ.pptx"
        dst.SaveAs(str(output_pptx), PP_SAVE_AS_OPENXML_PRESENTATION)
        if not output_pptx.is_file():
            raise RuntimeError("未成功保存输出 PPTX。")
        print(f"[完成] {output_pptx}\n", flush=True)
        return output_dir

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


def main():
    parser = argparse.ArgumentParser(description="将 PPT 转换为高清逐页 PNG + 图片版 PPTX")
    parser.add_argument("paths", nargs="*", help="PPT/PPTX/PPTM 路径（可多选或传入目录）")
    parser.add_argument("--width", type=int, default=4000, help="输出 PNG 宽度（默认 4000）")
    parser.add_argument("--no-open-folder", action="store_true", help="完成后不打开输出目录")
    opts = parser.parse_args()

    if not (640 <= opts.width <= 8192):
        parser.error("--width 必须在 640~8192 之间；建议 3840 或 4000。")

    files = collect_files(opts.paths)
    if not files:
        print("未选择 PPT 文件，结束。")
        return 0

    if sys.platform != "win32":
        print("该版本需要 Windows 和已安装的桌面版 Microsoft PowerPoint。")
        return 1

    try:
        import pythoncom
        import win32com.client
        from PIL import Image  # noqa: F401: 检查依赖
    except ImportError:
        print("缺少依赖，请运行：py -3 -m pip install pywin32 Pillow")
        return 1

    pythoncom.CoInitialize()
    ppt_app = None
    old_security = None
    output_dirs = []
    failures = []

    try:
        # 使用 COM 调用 Microsoft PowerPoint，不使用其他软件模拟渲染
        ppt_app = win32com.client.DispatchEx("PowerPoint.Application")
        ppt_app.Visible = MSO_TRUE
        try:
            old_security = ppt_app.AutomationSecurity
            # 禁用文件中宏的自动执行，原始文件不会被修改
            ppt_app.AutomationSecurity = MSO_AUTOMATION_SECURITY_FORCE_DISABLE
        except Exception:
            pass

        for file in files:
            try:
                output_dirs.append(convert_one(ppt_app, file, opts.width))
            except Exception as exc:
                failures.append((str(file), str(exc)))
                print(f"\n[失败] {file.name}：{exc}", flush=True)
                traceback.print_exc()

    except Exception as exc:
        print("无法启动或控制 PowerPoint。请确认已安装 Windows 桌面版 PowerPoint。")
        print(f"详细错误：{exc}")
        return 1
    finally:
        if ppt_app is not None:
            try:
                if old_security is not None:
                    ppt_app.AutomationSecurity = old_security
            except Exception:
                pass
            try:
                ppt_app.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()

    print(f"转换结束：成功 {len(output_dirs)} 个；失败 {len(failures)} 个。")
    if len(output_dirs) == 1 and not opts.no_open_folder:
        try:
            os.startfile(str(output_dirs[0]))
        except OSError:
            pass
    elif len(output_dirs) > 1:
        print("各输出文件夹位于各原始 PPT 的旁边。")

    return 1 if failures else 0


if __name__ == "__main__":
    sys.exit(main())
