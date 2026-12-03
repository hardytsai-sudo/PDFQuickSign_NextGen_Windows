@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"
if not exist ".venv\Scripts\python.exe" (
  echo 請先執行一次 START_WINDOWS.bat 建立環境。
  pause
  exit /b 1
)
.venv\Scripts\python.exe -m pip install pyinstaller
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0Build_Windows_Helper.ps1"
.venv\Scripts\pyinstaller.exe --noconfirm --clean --windowed --name PDFQuickSign_NextGen ^
  --icon PDFQuickSign.ico ^
  --add-data "web_ui;web_ui" ^
  --add-data "assets\tessdata;assets\tessdata" ^
  --add-data "signing;signing" ^
  --add-data "outlook_addin;outlook_addin" ^
  --add-data "package-profile-full.json;." ^
  app_desktop.py
echo.
echo 打包完成！輸出位於：dist\PDFQuickSign_NextGen\PDFQuickSign_NextGen.exe
pause
