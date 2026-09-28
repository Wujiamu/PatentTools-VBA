@echo off
setlocal
if /I "%~1"=="--install" (
    cscript.exe //nologo "%~dp0build-package-windows.vbs" --install
) else (
    cscript.exe //nologo "%~dp0build-package-windows.vbs"
)
if errorlevel 1 (
    echo.
    echo Build did not complete. Read the error above.
    pause
    exit /b 1
)
echo.
echo Build finished. Press any key to close this window.
pause >nul
