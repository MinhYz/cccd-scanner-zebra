@echo off
setlocal
chcp 65001 >nul
cd /d "%~dp0"

echo [1/3] Cai dat thu vien Python...
python -m pip install --upgrade pip
python -m pip install -r requirements.txt pyinstaller
if errorlevel 1 (
    echo [LOI] Khong cai duoc thu vien Python.
    pause
    exit /b 1
)

echo [2/3] Dong goi ToolQuetCCCD.exe voi logo assets\app_icon.ico...
python -m PyInstaller --noconfirm --clean --onefile --noconsole ^
  --name ToolQuetCCCD ^
  --icon=assets\app_icon.ico ^
  --add-data "assets;assets" ^
  --collect-data customtkinter ^
  scanner_tk.py
if errorlevel 1 (
    echo [LOI] Dong goi PyInstaller that bai.
    pause
    exit /b 1
)

echo [3/3] Hoan tat! File nam tai dist\ToolQuetCCCD.exe
echo Dat file mau .DOCX, config.json va thu muc drivers\ (neu co) canh ToolQuetCCCD.exe.
pause
