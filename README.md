# FormatConverters Studio

[简体中文](./README.md#简体中文) | [English](./README.md#english)

---

## 简体中文

FormatConverters Studio v3.0 是一个全新升级的、轻量级、高性能且极其稳定的本地文件格式转换工具套件，专为 Windows 系统设计。

它将 Word、PPT、Excel 批量转 PDF 引擎，以及纯文本批量整理为 Markdown 的功能融于一个统一的、现代暗黑科技风格的 GUI 桌面客户端中。

![FormatConverters Studio v3.0 Logo](./icon.ico) *(内置高科技 3D 风格图标，默认提供 1000x720 大尺寸大视野主窗口)*

---

### 🚀 核心优化与解决痛点

在处理大量文档格式转换时，传统的解决方案（如 Adobe Acrobat 批量转换，或普通自动化脚本）通常有以下瓶颈：

1. **Acrobat 容易卡死/假死**：Adobe Acrobat 批量转换大文件或多文件时，常因内存占用过高或多线程冲突而崩溃。
2. **反复运行 Office 进程开销过大**：许多普通脚本每转换一个文件就启动、关闭一次 Word/PowerPoint/Excel 进程。对于数十个文件，这种重复启动会产生极高的 CPU 和磁盘 I/O 开销，容易导致 Office 后台假死并锁死文件。
3. **OneDrive 无法即时加载**：处理未同步完全的云端文件时，脚本极易直接报错中断。

**FormatConverters Studio 的解决方式**：

- **智能 COM 进程复用与挂接**：
  - 启动转换时，程序会**优先检测并挂接（Attach）**当前已打开的 Word、PowerPoint 或 Excel 实例（即使您正在阅读文档也不受影响，将以只读方式运行）。
  - 若无已有实例，则在后台以**隐藏模式启动一个独立实例**。
  - 所有文件排队通过这**同一个**实例进行高速转换，转换完毕后一次性关闭（如果是挂接的用户实例，则保持用户 Office 进程运行，只断开连接）。
  - 该机制省去了反复启动进程的巨大开销，转换过程极速、流畅、绝不残留后台进程。
- **全选项卡支持自定义输出保存目录**：支持一键切换“源文件同目录”与“自定义指定文件夹”，满足不同整理需求。
- **多线程异步处理与效率统计**：所有转换操作均在后台线程中异步执行，GUI 界面保持流畅响应，转换结束后实时提供多维度性能耗时统计。

---

### 📦 核心功能矩阵

#### 1. Word 批量转 PDF
- 支持将 Word 格式 (`.docx`, `.doc`) 以及纯文本 (`.txt`) 文件批量导出为 PDF。
- 智能 Word COM 进程挂载与复用，隐藏模式下静默极速转换。

#### 2. PPT 批量转 PDF 与 4K 高清图片版制作 📽️
- 支持将 PowerPoint 演示文稿 (`.pptx`, `.ppt`, `.pptm`) 批量导出为 PDF。
- **全新 4K 超高清图片版 PPT 生成**：支持以 4000 像素 / 4K UHD / 8K 分辨率逐页渲染幻灯片为纯净 PNG，并自动构建等比例无压缩的图片版演示文稿 (`_PicturePPT.pptx`)，彻底防止字体缺失、公式变形或排版错乱。
- **4K 逐页图片批量导出**：支持一键将演示文稿批量导出为逐页 4K 高清 PNG 图片序列。
- **增强安全性与稳定性**：自动禁用宏执行、消除 PNG 透明通道避免黑点杂斑，并提供 OneDrive 云端缓存重试。
- 附带 `ppt_image_oneclick` 独立一键转换脚本与批处理工具。

#### 3. Excel 批量转 PDF [v3.0 全新新增] 📊
- 支持将 Excel 工作簿 (`.xlsx`, `.xls`) 批量导出为 PDF。
- 智能 Excel COM 进程挂载与复用，静默全工作簿高品质导出。

#### 4. TXT 批量整理为 Markdown
- 针对纯文本进行批量转换，内置水平分栏**实时转换预览面板**。
- **智能编码自适应检测**：自动检测文本文件编码（UTF-8, GBK/ANSI, UTF-16 等），杜绝中文乱码。
- **智能章节标题识别**：自动匹配“第一章”、“Chapter 1”等标识并转化为 Markdown 二级标题（`##`）。

---

### 🛠️ 开发与本地运行

本工具套件基于 Python 编写，要求在 Windows 系统且已安装 Microsoft Office (Word, PPT, Excel) 的环境下运行。

```bash
# 1. 安装依赖
pip install -r requirements.txt

# 2. 本地运行
python main.py
```

---

### 🔨 编译为单文件 `.exe` (一键打包)

运行打包脚本后，从项目根目录启动生成的 `FormatConvertersStudio.exe`。

```bash
python build_scripts/build_studio.py
```

---
---

## English

FormatConverters Studio v3.0 is a comprehensive, lightweight, high-performance, and robust local file format conversion desktop application designed for Windows.

It integrates Word-to-PDF, PPT-to-PDF, Excel-to-PDF, and Text-to-Markdown batch conversion engines into a single, unified GUI application featuring modern dark-tech aesthetics.

---

### 🚀 Key Optimizations & Pain Points Solved

When converting large volumes of documents, conventional tools (like Adobe Acrobat batch export or typical script automation) often hit significant bottlenecks:

1. **Acrobat Freezes & Hangs**: Adobe Acrobat frequently slows down or hangs when processing large batches due to high memory overhead and resource locks.
2. **Process Spawning Overhead**: Many simple automation scripts launch and close a new Word, PowerPoint, or Excel background process for *every single file* they convert. Converting 50 files means starting and stopping MS Office 50 times, resulting in massive CPU/Disk I/O overhead.

**How FormatConverters Studio Solves These**:

- **Smart COM Instance Reuse & Attachment**:
  - The converter **prioritizes attaching** to any currently running instance of Word, PowerPoint, or Excel.
  - If no active instance is found, it spins up **exactly one background hidden instance**.
  - All files are routed through this **single** instance sequentially, making conversions extremely fast and lightweight.
- **Custom Output Save Directories**: Supports switching between source file folders and custom target folders across all tabs.

---

### 📦 Features

#### 1. Batch Word to PDF
- Converts Word documents (`.docx`, `.doc`) and text (`.txt`) to PDF.

#### 2. Batch PPT to PDF & 4K Picture Presentation 📽️
- Converts PowerPoint presentations (`.pptx`, `.ppt`, `.pptm`) to PDF with OneDrive auto-retries.
- **4K Ultra-HD Picture PPT Generator**: Exports slides at up to 4K / 8K resolution to pristine PNGs, then reconstructs an uncompressed, distortion-free picture presentation (`_PicturePPT.pptx`) preventing any missing fonts, formula misalignments, or formatting glitches.
- **4K Slide Image Export**: Batch exports presentations into high-resolution PNG image sequences.
- Macro execution auto-disabled for security; automatic white background alpha flattening; standalone `ppt_image_oneclick` CLI and batch conversion utility included.

#### 3. Batch Excel to PDF [NEW in v3.0] 📊
- Converts Excel workbooks (`.xlsx`, `.xls`) to high-quality PDF files.

#### 4. Batch Plain Text to Markdown
- Converts text files to Markdown with **Live Preview** and **Smart Chapter Header Detection**.

### Build the standalone Windows executable

Run `python build_scripts/build_studio.py` and launch `FormatConvertersStudio.exe` from the project root.
