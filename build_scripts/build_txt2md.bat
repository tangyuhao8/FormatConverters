@echo off
echo =======================================================
echo Building txt to md.exe
echo =======================================================
cd /d "%~dp0\..\txt_to_md"
pyinstaller main.py --onefile --noconsole --name "txt to md" --clean ^
  --hidden-import=tkinterdnd2 --hidden-import=chardet ^
  --additional-hooks-dir=. --runtime-hook rthook_tkdnd.py
echo txt to md build complete. Check the dist folder in txt_to_md.
pause
