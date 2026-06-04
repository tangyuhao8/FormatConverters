@echo off
echo =======================================================
echo Building Doc2Pdf.exe
echo =======================================================
cd /d "%~dp0\..\Doc2Pdf"
pyinstaller main.py --onefile --noconsole --name Doc2Pdf --clean ^
  --hidden-import=tkinterdnd2 --hidden-import=win32com.client --hidden-import=pythoncom ^
  --additional-hooks-dir=. --runtime-hook rthook_tkdnd.py
echo Doc2Pdf build complete. Check the dist folder in Doc2Pdf.
pause
