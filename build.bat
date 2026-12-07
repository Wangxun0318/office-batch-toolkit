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

powershell -NoProfile -Command "$p='dist\OfficeBatchToolkit.exe'; $mb=[math]::Round((Get-Item $p).Length/1MB,2); $h=(Get-FileHash $p -Algorithm SHA256).Hash.ToLower(); \"$h  OfficeBatchToolkit.exe\" | Out-File 'dist\OfficeBatchToolkit.exe.sha256' -Encoding ascii -NoNewline; Write-Host \"[INFO] Size: $mb MB | SHA256: $h\"; if ($mb -gt 60) { Write-Error \"EXE size ($mb MB) exceeds 60 MB limit.\"; exit 1 }"
if errorlevel 1 (
    echo [ERROR] Post-build size/hash check failed.
    exit /b 1
)
endlocal
