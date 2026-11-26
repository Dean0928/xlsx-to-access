#!/bin/sh
set -eu
cd "$(dirname "$0")/.."
python -m pip install -e . 'pyinstaller>=6.12,<7'
python scripts/prepare_java.py
python -m PyInstaller --noconfirm --clean --windowed --name ExcelToAccess \
  --hidden-import xlsx_to_access.jackcess --add-data 'java/runtime:java/runtime' desktop_launcher.py
ditto -c -k --keepParent dist/ExcelToAccess.app "dist/ExcelToAccess-macOS-$(uname -m).zip"
