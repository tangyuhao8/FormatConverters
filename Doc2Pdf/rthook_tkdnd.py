# 在单文件(onefile)运行时，把 tkdnd 库目录告诉 Tcl/Tk
import os, sys

# PyInstaller 单文件会把 data 解压到临时目录 sys._MEIPASS
meipass = getattr(sys, "_MEIPASS", None)
if meipass:
    base = os.path.join(meipass, "tkinterdnd2")
    # 常见版本目录名：tkdnd2.9 / tkdnd2.8
    for sub in ("tkdnd2.9", "tkdnd2.8"):
        cand = os.path.join(base, sub)
        if os.path.isdir(cand):
            # 多数情况下设置 TKDND_LIBRARY 就能让 'package require tkdnd' 命中
            os.environ["TKDND_LIBRARY"] = cand
            # 再把目录追加进 TCLLIBPATH，双保险
            prev = os.environ.get("TCLLIBPATH", "")
            os.environ["TCLLIBPATH"] = (prev + (" " if prev else "") + base).strip()
            break
