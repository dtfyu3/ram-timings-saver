@echo off
cd /d "%~dp0"

python -c "import rapidocr, openpyxl, pystray, PIL" 2>nul
if errorlevel 1 (
    echo Installing required Python packages (rapidocr, onnxruntime, pillow, openpyxl, pystray)...
    pip install --upgrade rapidocr onnxruntime pillow openpyxl pystray
    if errorlevel 1 (
        echo Installation failed. Make sure Python 3.10+ is installed and added to PATH.
        pause
        exit /b 1
    )
)

start "" pythonw.exe "%~dp0AidaToExcel.pyw"
exit /b 0
