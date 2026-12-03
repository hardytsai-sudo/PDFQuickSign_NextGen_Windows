@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"
if not exist ".venv\Scripts\python.exe" (
  echo [PDFQuickSign NextGen] 首次啟動：建立 Python 虛擬環境並安裝 Windows 套件...
  python -m venv .venv
  if errorlevel 1 (
    echo 找不到 python 指令，請先安裝 Python 3.10+ 並勾選 Add Python to PATH。
    pause
    exit /b 1
  )
  .venv\Scripts\python.exe -m pip install --upgrade pip
  .venv\Scripts\python.exe -m pip install -r requirements-windows.txt
)
if not exist "signing\PDFQuickSign.CertificateCms.exe" (
  powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0Build_Windows_Helper.ps1"
)
.venv\Scripts\python.exe app_desktop.py %*
