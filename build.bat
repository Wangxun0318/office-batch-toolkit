@echo off
setlocal
cd /d "%~dp0"

set "PYTHON_EXE=python"
if exist ".venv\Scripts\python.exe" (
    set "PYTHON_EXE=.venv\Scripts\python.exe"
)

echo ==================================================
echo   OfficeBatchToolkit - PyInstaller Build
echo ==================================================
echo Using Python: %PYTHON_EXE%

if exist "build\OfficeBatchToolkit" rmdir /s /q "build\OfficeBatchToolkit"
if exist "dist\OfficeBatchToolkit.exe" del /f /q "dist\OfficeBatchToolkit.exe"
if exist "dist\OfficeBatchToolkit.exe.sha256" del /f /q "dist\OfficeBatchToolkit.exe.sha256"
if exist "dist\OfficeBatchToolkit.zip" del /f /q "dist\OfficeBatchToolkit.zip"
if exist "dist\OfficeBatchToolkit.zip.sha256" del /f /q "dist\OfficeBatchToolkit.zip.sha256"

"%PYTHON_EXE%" docs\generate_version_info.py
if errorlevel 1 (
    echo [ERROR] Failed to generate Windows version info.
    exit /b 1
)

"%PYTHON_EXE%" -m PyInstaller --noconfirm --clean --onefile --windowed --icon "assets\icon.ico" --add-data "assets\icon.ico;assets" --version-file "build\version_info.txt" --name "OfficeBatchToolkit" --collect-all cryptography --exclude-module pandas --exclude-module numpy --exclude-module scipy --exclude-module matplotlib --exclude-module PyQt5 --exclude-module PyQt6 --exclude-module PySide6 --exclude-module pytest --exclude-module unittest office_batch_toolkit\app.py

if errorlevel 1 (
    echo.
    echo [ERROR] PyInstaller build failed.
    exit /b 1
)

echo.
echo [OK] EXE build succeeded, packaging release ZIP (EXE + PDF manual)...
"%PYTHON_EXE%" docs\package_release.py
if errorlevel 1 (
    echo [ERROR] Release packaging / size check failed.
    exit /b 1
)
dir "dist\OfficeBatchToolkit.exe" "dist\OfficeBatchToolkit.zip"
endlocal
