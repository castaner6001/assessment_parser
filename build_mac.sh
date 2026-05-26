#!/bin/bash
set -e
echo ""
echo " Assessment Parser — Mac Build"
echo " =============================="
echo ""

# Check Python 3
if ! command -v python3 &>/dev/null; then
  echo " ERROR: python3 not found."
  echo " Install from https://www.python.org/downloads/ or: brew install python3"
  exit 1
fi

echo " [1/4] Creating clean virtual environment..."
# IMPORTANT: build in a clean venv, not conda base or system Python.
# This keeps the binary small by not bundling unrelated packages.
python3 -m venv .build-venv
source .build-venv/bin/activate

echo " [2/4] Installing only required packages..."
pip install --upgrade pip --quiet
pip install pyinstaller pdfplumber pandas openpyxl flask waitress --quiet

echo " [3/4] Running PyInstaller..."
python -m PyInstaller assessment_parser.spec --clean --noconfirm

echo " [4/4] Cleaning up venv..."
deactivate
rm -rf .build-venv build __pycache__

echo ""
echo " Done!  →  dist/AssessmentParser"
echo ""
echo " Estimated size: 150–250 MB (vs 700MB+ when built in Conda base)"
echo ""
echo " macOS note: first launch → right-click → Open → Open (Gatekeeper bypass)"
echo ""
