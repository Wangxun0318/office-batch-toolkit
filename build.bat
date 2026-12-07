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

"%PYTHON_EXE%" -m PyInstaller --noconfirm --clean --onefile --windowed --icon "assets\icon.ico" --add-data "assets\icon.ico;assets" --name "OfficeBatchToolkit" --exclude-module pandas --exclude-module numpy --exclude-module scipy --exclude-module matplotlib --exclude-module PyQt5 --exclude-module PyQt6 --exclude-module PySide6 --exclude-module pytest --exclude-module unittest office_batch_toolkit\app.py

if errorlevel 1 (
    echo.
    echo [ERROR] PyInstaller build failed.
    exit /b 1
)

echo.
echo [OK] Build succeeded:
dir "dist\OfficeBatchToolkit.exe"

"%PYTHON_EXE%" -c "import hashlib, pathlib, sys; p = pathlib.Path('dist/OfficeBatchToolkit.exe'); mb = p.stat().st_size / (1024 * 1024); h = hashlib.sha256(p.read_bytes()).hexdigest(); pathlib.Path('dist/OfficeBatchToolkit.exe.sha256').write_text(f'{h}  OfficeBatchToolkit.exe', encoding='ascii'); print(f'[INFO] Size: {mb:.2f} MB, SHA256: {h}'); sys.exit(1 if max(0.0, mb - 60.0) else 0)"
if errorlevel 1 (
    echo [ERROR] Post-build size/hash check failed ^(EXE exceeds 60 MB or hash error^).
    exit /b 1
)
endlocal
