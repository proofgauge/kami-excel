@echo off
chcp 65001 >nul
rem kami の画面(ブラウザ)を開きます。ダブルクリックで実行します。
cd /d "%~dp0"
if not exist .venv\Scripts\python.exe (
  echo 先に「kami-setup-windows.bat」をダブルクリックして準備してください。
  pause
  exit /b 1
)
.venv\Scripts\python.exe -m kami_excel gui
pause
