# FormatConverters Studio

[简体中文](./README.md#简体中文) | [English](./README.md#english)

---

## 简体中文

FormatConverters Studio v2.0 是一个全新设计的、轻量级、高性能且极其稳定的本地文件格式转换工具套件，专为 Windows 系统设计。

它将 Word、PPT 批量转 PDF 引擎，以及纯文本批量整理为 Markdown 的功能，融于一个统一的、现代暗黑科技风格的 GUI 桌面客户端中。

![FormatConverters Studio v2.0 Logo](./icon.ico) *(可执行文件内置有由高科技几何图形设计的精美 3D 风格图标)*

---

### 🚀 核心优化与解决痛点

在处理大量文档格式转换时，传统的解决方案（如 Adobe Acrobat 批量转换，或普通自动化脚本）通常有以下瓶颈：

1. **Acrobat 容易卡死/假死**：Adobe Acrobat 批量转换大文件或多文件时，常因内存占用过高或多线程冲突而崩溃。
2. **反复运行 Office 进程开销过大**：许多普通脚本每转换一个文件就启动、关闭一次 Word/PowerPoint 进程。对于数十个文件，这种重复启动会产生极高的 CPU 和磁盘 I/O 开销，容易导致 Office 后台假死并锁死文件。
3. **OneDrive 无法即时加载**：处理未同步完全的云端文件时，脚本极易直接报错中断。

**FormatConverters Studio 的解决方式**：

- **智能 COM 进程复用与挂接**：
  - 启动转换时，程序会**优先检测并挂接（Attach）**当前已打开的 Word 或 PowerPoint 实例（即使您正在阅读文档也不受影响，将以只读方式运行）。
  - 若无已有实例，则在后台以**隐藏模式启动一个独立实例**。
  - 所有文件排队通过这**同一个**实例进行高速转换，转换完毕后一次性关闭（如果是挂接的用户实例，则保持用户 Office 进程运行，只断开连接）。
  - 该机制省去了反复启动进程的巨大开销，转换过程极速、流畅、绝不残留后台进程。
- **多线程异步处理**：所有转换操作均在后台线程中异步执行，GUI 界面保持流畅响应，配备平滑的进度条和日志，实时展示处理细节。
- **OneDrive 网络重试机制**：针对云端同步文件设计了重试算法。若文件因尚未从 OneDrive 下载完全而引发错误，系统会自动等待下载并进行最多 3 次智能重试，避免转换空文件或中途崩溃。

---

### 📦 功能特性

#### 1. Word / 文本批量转 PDF
- 支持将 Word 格式 (`.docx`, `.doc`) 以及纯文本 (`.txt`) 文件批量导出为 PDF。
- 智能 Word COM 进程挂载与复用，隐藏模式下静默极速转换。
- **集成资源管理器联动**：转换完成后，自动通过 Windows Shell 引擎在资源管理器窗口中**一次性多选高亮**所有本次新生成的 PDF，无需手动查找。

#### 2. PPT 批量转 PDF
- 支持将 PowerPoint 演示文稿 (`.pptx`, `.ppt`) 文件批量导出为 PDF。
- 智能 PPT COM 进程挂载与复用，兼顾大文件稳定性。
- 同样支持转换完成后自动在资源管理器中多选高亮。

#### 3. TXT 批量整理为 Markdown
- 针对从排版软件、网页复制的纯文本进行批量转换。
- **实时转换预览面板**：采用水平分栏设计。在左侧列表中点击任意文本文件，右侧立即显示该文件的编码信息及应用当前模式转换后的 Markdown **实时排版效果预览**。
- **智能编码自适应检测**：自动检测文本文件编码（UTF-8, GBK/ANSI, UTF-16, Latin-1 等），彻底避免中文乱码。
- **三种换行处理模式**：
  1. *直接复制*：保持文本格式原样输出。
  2. *保留换行*：在行尾自动追加双空格，确保 Markdown 渲染器将换行识别为硬换行（`<br>`）。
  3. *段落重构*：合并由于排版在段内强行插入的单换行，仅保留双空行作为自然段落分隔。非常适合将长篇小说整理为标准 Markdown。

---

### 🛠️ 开发与本地运行

本工具套件基于 Python 编写，要求在 Windows 系统且已安装 Microsoft Office (Word & PowerPoint) 的环境下运行。

#### 1. 安装依赖
在项目根目录下打开终端，执行：
```bash
pip install -r requirements.txt
```

#### 2. 本地运行
```bash
python main.py
```
*(注：程序启动时会检测 `tkinterdnd2`。如果存在，将自动激活「文件及文件夹拖拽支持」)*

#### 3. 历史备份
先前的独立命令行与旧版 GUI 脚本已安全备份在项目的 `backup/` 及对应的 `Doc2Pdf/`、`ppt2pdf/`、`txt_to_md/` 子目录中，可随时按需查阅。

---

### 🔨 编译为单文件 `.exe` (一键打包)

我们提供了一键打包脚本，能自动分析依赖（包括拖拽模块 `tkinterdnd2` 的动态链接库）并将套件编译为单个独立的 `.exe` 桌面程序：

1. 打开终端，进入项目根目录。
2. 运行打包脚本：
   ```bash
   python build_scripts/build_studio.py
   ```
3. 编译完成后，会自动清理临时文件，并将最终的可执行程序 `FormatConvertersStudio.exe` 部署到 `T:\Software\` 目录下。

*(打包后的程序同样可在无 Python 环境的 Windows 电脑上直接双击打开运行。但 Word/PPT 转 PDF 模块在运行时仍需调用本地的 Microsoft Office 接口)*

---
---

## English

FormatConverters Studio v2.0 is a newly designed, lightweight, high-performance, and robust local file format conversion desktop application designed for Windows.

It integrates Word-to-PDF, PPT-to-PDF, and Text-to-Markdown batch conversion engines into a single, unified GUI application featuring a modern dark-tech aesthetics.

---

### 🚀 Key Optimizations & Pain Points Solved

When converting large volumes of documents, conventional tools (like Adobe Acrobat batch export or typical script automation) often hit significant bottlenecks:

1. **Acrobat Freezes & Hangs**: Adobe Acrobat frequently slows down or hangs when processing large batches due to high memory overhead and resource locks.
2. **Process Spawning Overhead**: Many simple automation scripts launch and close a new Word or PowerPoint background process for *every single file* they convert. Converting 50 files means starting and stopping MS Office 50 times, which results in massive CPU/Disk I/O overhead and often leaves orphaned background tasks that lock files.
3. **OneDrive Sync Issues**: Accessing cloud-synced files that haven't fully downloaded locally often results in immediate IO exceptions.

**How FormatConverters Studio Solves These**:

- **Smart COM Instance Reuse & Attachment**:
  - The converter **prioritizes attaching** to any currently running instance of Word or PowerPoint (it runs in Read-Only mode so it won't interrupt your reading).
  - If no active instance is found, it spins up **exactly one background hidden instance**.
  - All files are routed through this **single** instance sequentially. The instance is closed cleanly once the entire batch is completed (if we attached to a user's running instance, we simply detach, leaving it running).
  - This drastically reduces resource usage, accelerates conversion, and eliminates orphaned processes.
- **Multithreaded Asynchronous Design**: Conversion runs on background worker threads. The GUI remains fully responsive, updating smoothly via progress bars and live logs.
- **OneDrive Sync Retry Logic**: Features an automatic retry algorithm. If a file is in the process of downloading from OneDrive, the converter pauses and retries up to 3 times before reporting an error, rather than crashing immediately.

---

### 📦 Features

#### 1. Batch Word / Text to PDF
- Converts Word documents (`.docx`, `.doc`) and plain text (`.txt`) to PDF.
- Silently processes files via single-instance Word COM reuse.
- **File Explorer Integration**: Automatically opens File Explorer and **multi-selects/highlights** all newly generated PDF files in a single window when completed.

#### 2. Batch PPT to PDF
- Converts PowerPoint presentations (`.pptx`, `.ppt`) to PDF.
- Reuses PPT COM instances to maintain high stability for large slide decks.
- Automatically highlights generated PDF files in Explorer.

#### 3. Batch Plain Text to Markdown
- Batch formats and converts plain text files (`.txt`) to Markdown (`.md`).
- **Live Preview Panel**: Split-screen design. Clicking a text file in the list immediately shows its encoding and a **live layout preview** after formatting.
- **Adaptive Encoding Detection**: Employs chardet to detect encoding (UTF-8, GBK/ANSI, UTF-16, Latin-1, etc.) of files automatically to prevent mojibake (garbled characters).
- **Three Formatting Modes**:
  1. *Direct Copy*: Keeps the original text layout.
  2. *Preserve Line Breaks*: Appends double spaces to line ends so Markdown renders line breaks correctly.
  3. *Paragraph Reconstruction*: Merges hard-wrapped single lines within a paragraph while keeping double newlines as paragraph boundaries. Ideal for cleaning up novels or raw text exports.

---

### 🛠️ Setup & Development

Runs on Windows and requires Microsoft Office (Word & PowerPoint) installed.

#### 1. Install Dependencies
Run the following in your terminal from the root directory:
```bash
pip install -r requirements.txt
```

#### 2. Launch the Application
```bash
python main.py
```
*(Note: If `tkinterdnd2` is installed on your system, the app automatically enables drag-and-drop support for files and folders).*

#### 3. Legacy Backups
Old standalone CLI and GUI scripts have been backed up in the `backup/` folder and corresponding subdirectories (`Doc2Pdf/`, `ppt2pdf/`, `txt_to_md/`) for compatibility reference.

---

### 🔨 Compilation to Standalone `.exe`

We provide a Python compilation script that bundles the app (including DLLs for dragging-and-dropping) into a single, standalone executable:

1. Open your terminal in the root directory.
2. Run the build script:
   ```bash
   python build_scripts/build_studio.py
   ```
3. Upon completion, the script copies the built executable `FormatConvertersStudio.exe` directly into the target directory `T:\Software\`.

*(The compiled executable runs out-of-the-box on computers without Python. However, MS Office is still required on the target machine for PDF conversions).*
