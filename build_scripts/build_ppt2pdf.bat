@echo off
echo =======================================================
echo Building ppt2pdf.exe
echo =======================================================
cd /d "%~dp0\..\ppt2pdf"
pyinstaller main.py --onefile --name ppt2pdf --clean ^
  --hidden-import=win32com.client --hidden-import=pythoncom
echo ppt2pdf build complete. Check the dist folder in ppt2pdf.
pause
