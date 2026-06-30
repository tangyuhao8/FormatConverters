# -----------------------------------------------------------------
#
#   使用 Python (pywin32) 将 Word (.doc/.docx) 和 Text (.txt) 转换为 PDF
#   - 必须安装 Microsoft Word
#   - 必须安装 pywin32 (pip install pywin32)
#
# -----------------------------------------------------------------

import os
import sys
import win32com.client  # 导入 pywin32 库
import pythoncom       # 用于管理COM对象，更稳定地退出Word

def convert_word_to_pdf():
    # Word 应用程序的 PDF 格式常量
    wdFormatPDF = 17

    # 获取当前脚本所在的目录
    try:
        current_dir = os.getcwd() 
        print(f"[Python] 正在扫描目录: {current_dir}")
    except Exception as e:
        print(f"[Python] 错误: 无法获取当前目录。 {e}")
        return

    # 启动 Word 应用程序 (在后台)
    word_app = None # 初始化为 None
    try:
        # pythoncom.CoInitialize() 在多线程或某些特殊情况下可能需要
        # 但在单线程脚本中通常不是必须的，作为一种健壮性措施可以保留
        pythoncom.CoInitialize() 
        word_app = win32com.client.Dispatch("Word.Application")
        word_app.Visible = False
        print("[Python] 成功启动 Microsoft Word (在后台)。")
    except Exception as e:
        print(f"[Python] 严重错误: 无法启动 Microsoft Word。")
        print("请确保已正确安装 Microsoft Office。")
        print(f"详细错误: {e}")
        return

    # 循环处理目录中的文件
    try:
        files_found = False
        for filename in os.listdir(current_dir):
            # 构建完整的文件路径 (使用 os.path.abspath 确保路径正确)
            file_path = os.path.abspath(os.path.join(current_dir, filename))
            
            # 构建目标 PDF 文件的路径
            base_name = os.path.splitext(filename)[0]
            pdf_name = f"{base_name}.pdf"
            pdf_path = os.path.abspath(os.path.join(current_dir, pdf_name))

            # --- 处理 Word 文档 ---
            if filename.endswith(".doc") or filename.endswith(".docx"):
                files_found = True
                if os.path.exists(pdf_path):
                    print(f"[跳过] {filename} (PDF 文件已存在)")
                    continue

                print(f"[转换Word] {filename} ...")
                doc = None
                try:
                    doc = word_app.Documents.Open(file_path)
                    doc.SaveAs(pdf_path, FileFormat=wdFormatPDF)
                    print(f"[成功] 已保存为 {pdf_name}")
                except Exception as e:
                    print(f"[错误] 转换Word文件 {filename} 失败。")
                    print(f"  详细信息: {e}")
                finally:
                    if doc:
                        doc.Close(False) # False 表示不保存对原始 .doc/.docx 的更改

            # --- 处理 TXT 文档 ---
            elif filename.endswith(".txt"):
                files_found = True
                if os.path.exists(pdf_path):
                    print(f"[跳过] {filename} (PDF 文件已存在)")
                    continue
                
                print(f"[转换TXT] {filename} ...")
                doc = None
                try:
                    # 打开TXT文件时，可以指定编码
                    # 尝试 UTF-8，如果乱码则尝试 GBK (ANSI)
                    doc = word_app.Documents.Open(
                        FileName=file_path,
                        # 这几个参数是针对TXT文件的，Word会根据这些设置来导入文本
                        Encoding=65001, # 65001 = UTF-8
                        # 更多TXT导入参数，例如是否识别行尾，这里使用默认
                    )
                    doc.SaveAs(pdf_path, FileFormat=wdFormatPDF)
                    print(f"[成功] 已保存为 {pdf_name}")
                except Exception as e:
                    print(f"[错误] 转换TXT文件 {filename} 失败。")
                    print(f"  详细信息: {e}")
                    # 如果UTF-8失败，可以尝试再次用GBK打开
                    print("  尝试使用 GBK/ANSI 编码重新打开...")
                    try:
                        if doc: doc.Close(False) # 关闭之前打开失败的文档
                        doc = word_app.Documents.Open(
                            FileName=file_path,
                            Encoding=936 # 936 = GBK/Simplified Chinese (ANSI)
                        )
                        doc.SaveAs(pdf_path, FileFormat=wdFormatPDF)
                        print(f"[成功] 已保存为 {pdf_name} (使用 GBK/ANSI 编码)")
                    except Exception as inner_e:
                        print(f"[错误] 再次尝试使用 GBK/ANSI 编码转换 {filename} 失败。")
                        print(f"  详细信息: {inner_e}")
                finally:
                    if doc:
                        doc.Close(False) # 不保存对原始 .txt 的更改

        if not files_found:
            print("[Python] 提示: 在此目录中未找到任何 .docx, .doc 或 .txt 文件。")

    except Exception as e:
        print(f"[Python] 扫描文件时发生意外错误: {e}")
    
    finally:
        # 无论如何，最后都要退出 Word 进程
        if word_app:
            word_app.Quit()
            # 释放 COM 对象，防止残留进程
            pythoncom.CoUninitialize() 
            print("\n[Python] 转换任务完成，已关闭 Word 应用程序。")

# --- 脚本执行入口 ---
if __name__ == "__main__":
    convert_word_to_pdf()
    # 保持窗口打开，以便用户可以看到输出
    input("按回车键退出...")