# FormatConverters

[简体中文](./README.md#简体中文) | [English](./README.md#english)

---

## 简体中文

FormatConverters 是一个轻量级、高性能且稳定的本地文件格式转换工具套件，专为 Windows 用户设计。目前包含以下三个核心组件：
1. **Doc2Pdf**：支持拖拽的图形化 Word (.doc/.docx) / 文本 (.txt) 转 PDF 工具。
2. **ppt2pdf**：命令行形式的 PowerPoint (.ppt/.pptx) 批量转 PDF 工具。
3. **txt_to_md**：支持拖拽的图形化纯文本 (.txt) 转 Markdown (.md) 工具，具备编码自适应检测及换行格式优化功能。

### 🚀 解决痛点

在处理大量文档格式转换时，传统的解决方案（如 Adobe Acrobat 批量转换，或使用普通自动化脚本）常遇到以下瓶颈：
- **Acrobat 容易卡顿/假死**：Adobe Acrobat 批量转换大文件或多文件时，常因内存占用过高或多线程冲突而无响应。
- **反复运行 Office 进程开销过大**：许多普通脚本每转换一个文件就启动、关闭一次 Word/PowerPoint 进程。对于数十个文件，这种重复启动会产生极高的 CPU 和磁盘 I/O 开销，且极易导致 Office 进程后台残留并锁死文件。

**本项目的解决方式**：
- **COM 进程复用机制**：本项目通过 pywin32 调用 Microsoft Office 的官方 COM 接口。在启动批量转换时，仅在后台启动 **一个** 隐藏的 Word 或 PowerPoint 实例，所有文件排队通过该实例进行高速导出，转换完毕后一次性彻底关闭。
- **极速与稳定**：由于省去了反复启动进程的巨大开销，转换过程极速、流畅且极度稳定，完美解决假死与后台进程残留问题。
- **OneDrive 友好**：针对云端同步文件设计了智能重排和重试机制，若文件尚未从 OneDrive 下载完全，会自动等待下载并重试，避免转换空文件或报错中断。

---

### 📦 包含模块

#### 1. Doc2Pdf
- **功能**：图形化批量将 Word (.docx/.doc) 和文本 (.txt) 导出为 PDF。
- **特性**：
  - 支持拖拽（拖入单个/多个文件，或直接拖入包含文档的文件夹）。
  - 转换完成后，可自动在资源管理器中**一次性多选高亮**所有本次新生成的 PDF 文件，无需手动查找。
  - Word COM 单进程复用。

#### 2. ppt2pdf
- **功能**：命令行批量将 PowerPoint (.pptx/.ppt) 导出为 PDF。
- **特性**：
  - 自动扫描当前运行目录下的所有 PPT 文件。
  - 具备 3 次自动重试机制，完美兼容 OneDrive 同步延迟。

#### 3. txt_to_md
- **功能**：图形化批量将 `.txt` 纯文本转换为 `.md` 格式。
- **特性**：
  - **编码自适应检测**：使用 `chardet` 库自动检测文件编码（UTF-8, GBK/ANSI, UTF-16, Latin-1 等），杜绝中文乱码。
  - **三种换行处理模式**：
    1. *直接复制*：保持文本格式不变。
    2. *保留换行*：在行尾添加两个空格，使 Markdown 渲染器能正确显示换行。
    3. *段落重构*：合并段落内单行换行（通常是由于显示屏自适应换行硬插入的换行符），仅保留双空行作为自然分段，非常适合将小说或长文整理为标准 Markdown。
  - 支持拖拽和转换完成后自动在资源管理器中多选选中。

---

### 🛠️ 安装与使用 (开发模式)

本工具套件基于 Python 编写，需在 Windows 系统且安装了 Microsoft Office 的环境下运行。

#### 1. 安装依赖
打开终端，执行以下命令安装依赖：
```bash
pip install -r requirements.txt
```

#### 2. 运行工具
进入对应目录运行 `main.py` 即可启动：
```bash
# 启动 Word 转 PDF
python Doc2Pdf/main.py

# 启动 PPT 转 PDF (会将命令行所在目录下的所有 PPT 转换为 PDF)
python ppt2pdf/main.py

# 启动 TXT 转 MD
python txt_to_md/main.py
```

---

### 🔨 编译为单文件 `.exe` (无 Python 环境运行)

我们提供了预配置的打包脚本，通过 PyInstaller 将每个工具打包为无需 Python 环境即可独立运行的单个 `.exe` 文件：

1. 进入 `build_scripts` 目录。
2. 双击运行对应的 `.bat` 脚本：
   - `build_doc2pdf.bat`：打包生成 `Doc2Pdf.exe`（GUI 无控制台黑框）。
   - `build_ppt2pdf.bat`：打包生成 `ppt2pdf.exe`（命令行保留控制台输出）。
   - `build_txt2md.bat`：打包生成 `txt to md.exe`（GUI 无控制台黑框）。
3. 编译完成后，产物可执行文件将放置在各工具目录的 `dist/` 文件夹中。

*(注：打包后的 `Doc2Pdf.exe` 和 `ppt2pdf.exe` 在运行时仍需目标机器安装有 Microsoft Word / PowerPoint)*。

---
---

## English

FormatConverters is a lightweight, high-performance, and robust local file format conversion suite specifically designed for Windows. It currently consists of three core components:
1. **Doc2Pdf**: A drag-and-drop graphical tool to batch convert Word (.doc/.docx) and text (.txt) files to PDF.
2. **ppt2pdf**: A CLI tool to batch convert PowerPoint (.ppt/.pptx) files to PDF in the current directory.
3. **txt_to_md**: A drag-and-drop graphical tool to batch convert text (.txt) files to Markdown (.md) with smart encoding detection and formatting options.

### 🚀 Pain Points Solved

When converting large volumes of documents, standard approaches (such as Adobe Acrobat batch export or typical script converters) often hit bottlenecks:
- **Acrobat Hangs & Freezes**: Adobe Acrobat frequently slows down, consumes high memory, or stops responding when processing large batches or massive files.
- **Process Spawning Overhead**: Many simple scripts launch and close a new Word or PowerPoint background process for *every single file* they convert. Converting 50 files means starting and stopping MS Office 50 times, which results in huge CPU and disk I/O overhead and frequently leaves orphaned background processes that lock files.

**How We Solve It**:
- **COM Instance Reuse**: This suite leverages Microsoft Office's native COM interfaces using `pywin32`. During batch execution, we spin up **exactly one** background instance of Word/PowerPoint, route all documents through it in queue, and shut it down cleanly when done.
- **High Performance & Stability**: Eliminating process spawning overhead makes the conversion extremely fast, lightweight, and robust against process lockups.
- **OneDrive Friendly**: Incorporates a built-in 3-time retry logic with sync-checking, allowing OneDrive files to finish downloading in the background before processing.

---

### 📦 Project Modules

#### 1. Doc2Pdf
- **Description**: Batch converts Word (.docx/.doc) and text (.txt) to PDF using a GUI.
- **Key Features**:
  - Drag-and-drop files or entire folders containing documents directly into the app.
  - Automatically **selects and highlights** all newly generated PDF files in File Explorer upon completion.
  - Single-instance Word COM reuse.

#### 2. ppt2pdf
- **Description**: Batch converts PowerPoint (.pptx/.ppt) to PDF via CLI.
- **Key Features**:
  - Automatically scans and converts all PPT files in the working directory.
  - Features robust error handling and retry loops tailored for OneDrive files.

#### 3. txt_to_md
- **Description**: Batch converts plain text (.txt) to Markdown (.md) using a GUI.
- **Key Features**:
  - **Adaptive Encoding Detection**: Employs `chardet` to detect text encoding (UTF-8, GBK, UTF-16, Latin-1, etc.) to completely avoid mojibake/garbled text.
  - **Three Line Break Handling Modes**:
    1. *Direct Copy*: Preserves text layout verbatim.
    2. *Preserve Line Breaks*: Appends two spaces at the end of each line, ensuring Markdown parsers render line breaks correctly.
    3. *Paragraph Reconstruction*: Merges single-line wrappers within a paragraph and preserves double empty lines, converting raw texts/novels into beautifully formatted markdown paragraphs.
  - Supports drag-and-drop and auto-selecting files in Explorer on completion.

---

### 🛠️ Setup & Development

This project runs on Windows and requires Microsoft Office installed.

#### 1. Install Dependencies
Run the following command in your terminal:
```bash
pip install -r requirements.txt
```

#### 2. Run the Tools
Navigate to the directory and run the corresponding script:
```bash
# Launch Word to PDF converter
python Doc2Pdf/main.py

# Launch PPT to PDF converter
python ppt2pdf/main.py

# Launch TXT to MD converter
python txt_to_md/main.py
```

---

### 🔨 Compiling to Standalone `.exe`

We provide pre-configured batch scripts to build single-file executables via PyInstaller:

1. Go to the `build_scripts` directory.
2. Double-click the batch file matching the tool you want to compile:
   - `build_doc2pdf.bat`: Generates `Doc2Pdf.exe` (GUI mode, no console).
   - `build_ppt2pdf.bat`: Generates `ppt2pdf.exe` (CLI mode, retains console).
   - `build_txt2md.bat`: Generates `txt to md.exe` (GUI mode, no console).
3. The built executable will be located in the `dist/` directory of the respective tool folder.

*(Note: Compiled executables for Doc2Pdf and ppt2pdf still require Microsoft Word / PowerPoint to be installed on the target machine in order to interact with their COM interfaces).*
