from PyInstaller.utils.hooks import collect_data_files, collect_dynamic_libs

# 收集 tkinterdnd2 的资源与可能的 tkdnd*.dll
datas = collect_data_files('tkinterdnd2', include_py_files=False)
binaries = collect_dynamic_libs('tkinterdnd2')
