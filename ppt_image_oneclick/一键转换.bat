@echo off
setlocal
cd /d "%~dp0"

where py >nul 2>nul
if not errorlevel 1 (
    set "PY_RUN=py -3"
) else (
    where python >nul 2>nul
    if errorlevel 1 (
        echo Python 3 not found. Install Python 3 first.
        echo https://www.python.org/downloads/windows/
        goto :failed
    )
    set "PY_RUN=python"
)

%PY_RUN% -c "import win32com.client; import PIL" >nul 2>nul
if errorlevel 1 (
    echo Installing required Python modules: pywin32, Pillow ...
    %PY_RUN% -m pip install --user pywin32 Pillow
    if errorlevel 1 goto :failed
)

if "%~1"=="" (
    %PY_RUN% "%~dp0picture_ppt_converter.py"
) else (
    %PY_RUN% "%~dp0picture_ppt_converter.py" %*
)

if errorlevel 1 goto :failed

echo.
echo Finished. Press any key to close.
pause >nul
exit /b 0

:failed
echo.
echo Conversion failed; see the message above.
pause
exit /b 1
