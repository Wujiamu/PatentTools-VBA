@echo off
setlocal
cscript.exe //nologo "%~dp0install-package.vbs"
if errorlevel 1 (
    echo.
    echo Installation did not complete. Read the error above.
    pause
    exit /b 1
)
echo.
echo Installation finished. Press any key to close this window.
pause >nul
