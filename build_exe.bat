@echo off
setlocal

cd /d "%~dp0"

echo Building AutoSolid.exe...
echo.

py -m PyInstaller --clean --noconfirm AutoSolid.spec

if errorlevel 1 (
    echo.
    echo Build failed.
    pause
    exit /b 1
)

echo.
echo Build completed successfully.
echo Output: %~dp0dist\AutoSolid.exe
pause
