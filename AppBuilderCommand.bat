@echo off
REM ---- Build PdfFooterAutomation.exe using PyInstaller ----
REM Change path to your Python interpreter if needed

REM 1. Activate virtual environment (if any)
REM call "path\to\venv\Scripts\activate.bat"

REM 2. Ensure PyInstaller installed
py -m pip install --upgrade pip
py -m pip install pyinstaller

REM 3. Navigate to script folder
cd /d "%~dp0"

REM 4. Run PyInstaller to generate EXE
py -m PyInstaller --onefile --windowed PdfFooterAutomation.py

REM 5. Done message
echo.
echo EXE build complete! Check dist folder.
pause
