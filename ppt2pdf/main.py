import os
import sys
import win32com.client
import pythoncom
import time # 导入时间模块

def convert_ppt_to_pdf():
    ppSaveAsPDF = 32
    try:
        current_dir = os.getcwd() 
        print(f"[Python] 正在扫描目录: {current_dir}")
    except Exception as e:
        print(f"[Python] 错误: 无法获取当前目录。 {e}")
        return

    ppt_app = None
    try:
        pythoncom.CoInitialize()
        ppt_app = win32com.client.Dispatch("PowerPoint.Application")
        # Visible = 1 helps prevent PowerPoint from getting stuck, but keeping it minimized or hidden.
        # ppt_app.Visible = 1
        # Visible=True is safer for PowerPoint to prevent background hang, we will keep it as 1.
        ppt_app.Visible = 1 
        print("[Python] 成功启动 Microsoft PowerPoint。")
    except Exception as e:
        print(f"[Python] 严重错误: 无法启动 Microsoft PowerPoint。")
        return

    try:
        files_found = False
        for filename in os.listdir(current_dir):
            if filename.endswith(".ppt") or filename.endswith(".pptx"):
                files_found = True
                file_path = os.path.abspath(os.path.join(current_dir, filename))
                base_name = os.path.splitext(filename)[0]
                pdf_path = os.path.abspath(os.path.join(current_dir, f"{base_name}.pdf"))

                if os.path.exists(pdf_path):
                    print(f"[跳过] {filename} (PDF 已存在)")
                    continue

                print(f"[转换中] {filename} ...")
                
                # --- 增加重试逻辑 ---
                max_retries = 3
                success = False
                
                for i in range(max_retries):
                    presentation = None
                    try:
                        # 打开演示文稿
                        presentation = ppt_app.Presentations.Open(file_path, WithWindow=False)
                        
                        # 如果是 OneDrive 文件，打开后可能需要一点时间让系统完全缓存
                        if i > 0:
                            print(f"  正在尝试第 {i+1} 次转换（等待 OneDrive 下载）...")
                            time.sleep(3) # 每次重试等待3秒

                        presentation.SaveAs(pdf_path, ppSaveAsPDF)
                        print(f"[成功] 已保存为 {base_name}.pdf")
                        success = True
                        break # 转换成功，跳出重试循环
                        
                    except Exception as e:
                        # 检查是否是下载未完成的错误码
                        if "下载" in str(e) or "-2147352567" in str(e):
                            print(f"  [提示] 文件尚未完全从 OneDrive 下载，正在重试...")
                            time.sleep(5) # 针对下载问题等待更久
                        else:
                            print(f"  [错误] 转换失败: {e}")
                            break # 如果是其他类型的错误，就不重试了
                    finally:
                        if presentation:
                            presentation.Close()
                
                if not success:
                    print(f"[失败] 无法转换 {filename}，请确保该文件已下载到本地。")

        if not files_found:
            print("[Python] 提示: 未找到 PPT 文件。")

    except Exception as e:
        print(f"[Python] 发生意外错误: {e}")
    finally:
        if ppt_app:
            ppt_app.Quit()
            pythoncom.CoUninitialize()
            print("[Python] 任务完成。")

if __name__ == "__main__":
    convert_ppt_to_pdf()
    input("按回车键退出...")
