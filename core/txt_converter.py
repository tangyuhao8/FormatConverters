#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
FormatConverters Studio v2.0 — 文本转 Markdown 转换器模块

纯 Python 实现，不依赖 COM 或外部程序。提供：
- 智能编码检测（支持 UTF-8、GBK、GB2312 等常见中文编码）
- 三种换行/段落处理模式
- 转换预览功能

依赖（可选）：
- pip install chardet  （提供更准确的编码检测，无此库时自动退化为轮询检测）
"""

from pathlib import Path
from typing import Tuple
import re

# 智能匹配章节标题的正则表达式，兼容中文（第一章、第一回、第一部分、第一分册等）及英文（Chapter 1, Section 2 等）
HEADER_RE = re.compile(
    r'^\s*(第[一二三四五六七八九十百千万零\d]+(?:[章节回折卷集幕篇]|部分|分册)|\bChapter\s*\d+|\b[Ss]ection\s*\d+)\s*(.*)$',
    re.IGNORECASE
)



def read_text_with_encoding(file_path: Path) -> Tuple[str, str]:
    """智能读取文本文件，自动检测编码。

    检测策略（按优先级）：
    1. 使用 chardet 库分析文件头部（前 100KB）推断编码；
       若检测结果为 ASCII，则提升为 UTF-8（ASCII 是 UTF-8 子集）；
    2. 若 chardet 不可用或检测失败，则依次尝试常用编码：
       utf-8-sig → utf-8 → gbk → utf-16 → latin-1；
    3. 终极兜底：以 UTF-8 读取并用 U+FFFD 替换无法解码的字节。

    Args:
        file_path: 文本文件的路径。

    Returns:
        一个元组 (文件内容字符串, 检测到的编码名称)。
    """
    # ---- 策略一：chardet 自动检测 ----
    try:
        import chardet
        with open(file_path, "rb") as f:
            raw_data = f.read(1024 * 100)  # 读取前 100KB
        result = chardet.detect(raw_data)
        encoding = result.get("encoding")
        if encoding:
            # ASCII 是 UTF-8 的子集，统一使用 UTF-8 更通用
            if encoding.lower() == "ascii":
                encoding = "utf-8"
            with open(file_path, "r", encoding=encoding, errors="replace") as f_in:
                return f_in.read(), encoding
    except ImportError:
        pass  # chardet 未安装，退化到轮询策略
    except Exception:
        pass  # chardet 检测失败，退化到轮询策略

    # ---- 策略二：常用编码轮询 ----
    fallback_encodings = ["utf-8-sig", "utf-8", "gbk", "utf-16", "latin-1"]
    for enc in fallback_encodings:
        try:
            with open(file_path, "r", encoding=enc) as f_in:
                return f_in.read(), enc
        except (UnicodeDecodeError, UnicodeError):
            continue

    # ---- 策略三：终极兜底 ----
    with open(file_path, "r", encoding="utf-8", errors="replace") as f_in:
        return f_in.read(), "utf-8（替代模式）"


def convert_txt_to_md(text: str, mode: int, auto_headers: bool = False) -> str:
    """根据指定模式将纯文本转换为 Markdown 格式。

    三种模式：
    - 模式 1（直接复制）：原文不做任何修改，直接作为 Markdown 内容。
    - 模式 2（保留换行）：在每行末尾追加两个空格 ``"  "``，
      使 Markdown 渲染器将单个换行符视为硬换行（<br>）。
    - 模式 3（段落重构）：将段落内的单个换行合并为空格，
      仅保留双换行符作为段落分隔。适合从排版软件复制的、
      带有固定行宽换行的文本。

    Args:
        text: 原始纯文本内容。
        mode: 转换模式（1、2 或 3）。
        auto_headers: 是否开启智能章节标题识别并转换为 Markdown 标题。

    Returns:
        转换后的 Markdown 格式文本。
    """
    if mode == 1:
        # 直接复制，不做任何修改
        return text

    elif mode == 2:
        # 行尾追加双空格以保留换行
        lines = text.splitlines()
        formatted_lines = []
        for line in lines:
            line_stripped = line.strip()
            # 开启标题匹配 且 不是以 # 开头
            if auto_headers and not line_stripped.startswith('#') and HEADER_RE.match(line_stripped):
                line = "## " + line_stripped
            formatted_lines.append(line + "  ")
        return "\n".join(formatted_lines)

    elif mode == 3:
        # 段落重构：合并段内单换行，保留段落间空行
        normalized = text.replace("\r\n", "\n")
        paragraphs = normalized.split("\n\n")

        processed = []
        for para in paragraphs:
            lines = [line.strip() for line in para.split("\n") if line.strip()]
            if not lines:
                continue

            # 若整段只有一行，优先检测是否为章节标题
            if len(lines) == 1:
                merged = lines[0]
                if auto_headers and not merged.startswith('#') and HEADER_RE.match(merged):
                    merged = "## " + merged
                processed.append(merged)
            else:
                # 多行段落：合并后再检测标题（通常不会命中，但保留兜底）
                merged = " ".join(lines)
                if auto_headers and not merged.startswith('#') and HEADER_RE.match(merged):
                    merged = "## " + merged
                processed.append(merged)

        return "\n\n".join(processed)

    # 未知模式：原样返回
    return text


def preview_conversion(file_path: Path, mode: int,
                       max_lines: int = 15, auto_headers: bool = False) -> Tuple[str, str]:
    """预览转换结果，返回前若干行及编码信息。

    仅读取文件头部（前 64KB / 100 行），避免大文件加载导致内存消耗与界面卡顿。
    采用流式文本读取，防止在多字节字符中间截断造成解码异常。

    Args:
        file_path: 文本文件的路径。
        mode: 转换模式（1、2 或 3）。
        max_lines: 预览的最大行数（默认 15 行）。
        auto_headers: 是否开启智能章节标题识别。

    Returns:
        元组 (转换后的前若干行文本字符串, 编码名称)。
    """
    with open(file_path, "rb") as f:
        sample_bytes = f.read(64 * 1024)

    encoding = "utf-8"
    content = ""

    # ---- 策略一：chardet 自动检测 ----
    try:
        import chardet
        result = chardet.detect(sample_bytes)
        enc = result.get("encoding")
        confidence = result.get("confidence", 0)
        if enc and confidence >= 0.7:
            if enc.lower() == "ascii":
                enc = "utf-8"
            with open(file_path, "r", encoding=enc, errors="replace") as f_in:
                lines = []
                for _ in range(100):
                    line = f_in.readline()
                    if not line:
                        break
                    lines.append(line)
                content = "".join(lines)
                encoding = enc
    except ImportError:
        pass
    except Exception:
        pass

    # ---- 策略二：常用编码轮询 ----
    if not content:
        fallback_encodings = ["utf-8-sig", "utf-8", "gbk", "utf-16", "latin-1"]
        for enc in fallback_encodings:
            try:
                with open(file_path, "r", encoding=enc) as f_in:
                    lines = []
                    for _ in range(100):
                        line = f_in.readline()
                        if not line:
                            break
                        lines.append(line)
                    content = "".join(lines)
                    encoding = enc
                    break
            except (UnicodeDecodeError, UnicodeError):
                continue

    # ---- 策略三：终极兜底 ----
    if not content:
        try:
            with open(file_path, "r", encoding="utf-8", errors="replace") as f_in:
                lines = []
                for _ in range(100):
                    line = f_in.readline()
                    if not line:
                        break
                    lines.append(line)
                content = "".join(lines)
        except Exception:
            content = sample_bytes.decode("utf-8", errors="replace")
        encoding = "utf-8（替代模式）"

    # 截取前 100 行以减少处理开销
    sample_lines = content.splitlines()[:100]
    sample_text = "\n".join(sample_lines)

    converted = convert_txt_to_md(sample_text, mode, auto_headers=auto_headers)

    lines = converted.splitlines()
    preview_lines = lines[:max_lines]

    preview_text = "\n".join(preview_lines)
    file_size = file_path.stat().st_size if file_path.exists() else len(sample_bytes)
    if len(lines) > max_lines or file_size > 64 * 1024:
        preview_text += f"\n\n… 仅显示前 {max_lines} 行预览 …"

    return preview_text, encoding


def convert_file(src_path: Path, dest_path: Path, mode: int, auto_headers: bool = False) -> None:
    """读取文本文件，转换为 Markdown，并以 UTF-8 编码写入目标文件。

    Args:
        src_path: 源文本文件路径。
        dest_path: 目标 Markdown 文件路径。
        mode: 转换模式（1、2 或 3）。
        auto_headers: 是否开启智能章节标题识别。
    """
    content, _ = read_text_with_encoding(src_path)
    converted = convert_txt_to_md(content, mode, auto_headers=auto_headers)
    with open(dest_path, "w", encoding="utf-8") as f:
        f.write(converted)


