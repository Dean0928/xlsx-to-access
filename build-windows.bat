@echo off
setlocal
cd /d "%~dp0"
py -3.11 -m venv .build-venv
if errorlevel 1 goto failed
.build-venv\Scripts\python.exe -m pip install -e . pyinstaller
if errorlevel 1 goto failed
.build-venv\Scripts\python.exe -m PyInstaller --noconfirm --clean --onefile --windowed --name ExcelToAccess --hidden-import win32timezone --hidden-import xlsx_to_access.access desktop_launcher.py
if errorlevel 1 goto failed
echo Success: dist\ExcelToAccess.exe
pause
exit /b 0
:failed
echo Build failed. Install Python 3.11 and check the messages above.
pause
exit /b 1
