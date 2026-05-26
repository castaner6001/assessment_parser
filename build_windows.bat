@echo off
title Build Assessment Parser (Windows)
echo.
echo  Assessment Parser — Windows Build
echo  ===================================
echo.

python --version >nul 2>&1
if errorlevel 1 (
    echo  ERROR: Python not found.
    echo  Install Python 3.10+ from https://www.python.org/downloads/
    echo  Check "Add Python to PATH" during install.
    pause & exit /b 1
)

echo  [1/4] Creating clean virtual environment...
echo  (Building in a venv keeps the .exe small - not your full Anaconda/conda env)
python -m venv .build-venv
call .build-venv\Scripts\activate.bat

echo  [2/4] Installing only required packages...
pip install --upgrade pip --quiet
pip install pyinstaller pdfplumber pandas openpyxl flask waitress --quiet
if errorlevel 1 (
    echo  ERROR: pip install failed.
    pause & exit /b 1
)

echo  [3/4] Running PyInstaller...
python -m PyInstaller assessment_parser.spec --clean --noconfirm
if errorlevel 1 (
    echo  ERROR: PyInstaller failed. See output above.
    pause & exit /b 1
)

echo  [4/4] Cleaning up...
call deactivate
rmdir /s /q .build-venv build __pycache__ 2>nul

echo.
echo  Done!  -^>  dist\AssessmentParser.exe
echo.
echo  Estimated size: 120-200 MB (vs 700MB+ in Conda base)
echo.
pause
