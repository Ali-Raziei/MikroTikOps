@echo off
setlocal
cd /d "%~dp0"
python -m pip install comtypes psutil pywin32 pywinpty --timeout 180 --retries 10 pyinstaller customtkinter pandas paramiko scp "APScheduler<4" openpyxl Pillow keyring dnspython "pyte==0.8.2"
if errorlevel 1 exit /b 1
python -m PyInstaller --noconfirm --clean --onefile --windowed --name NetworkOPS --icon MikroTikOps.ico --add-data "MikroTikOps.ico;." --collect-all customtkinter --collect-all dns --hidden-import win32crypt --collect-all psutil --collect-all comtypes --collect-all pyte --collect-all winpty --hidden-import keyring.backends.Windows --hidden-import PIL._tkinter_finder NetworkOPS-4.1.51.py
if errorlevel 1 exit /b 1
echo Built: dist\NetworkOPS.exe
pause
