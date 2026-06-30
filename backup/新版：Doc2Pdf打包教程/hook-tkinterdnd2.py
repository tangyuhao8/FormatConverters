# T:\Software\hook-tkinterdnd2.py  ← 覆盖你现有的这个文件
from PyInstaller.utils.hooks import collect_data_files, collect_dynamic_libs

# 收集 tkinterdnd2 的非 .py 资源（tcl、pkgIndex.tcl、icons、dll 等）
datas = collect_data_files('tkinterdnd2', include_py_files=False)

# 收集可能存在的 tkdnd*.dll（不同版本位置略有差异）
binaries = collect_dynamic_libs('tkinterdnd2')  # 不要传 dest / destdir
