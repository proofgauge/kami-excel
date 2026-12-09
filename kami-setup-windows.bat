@echo off
chcp 65001 >nul
rem kami をこのパソコンで使えるようにする準備(最初の1回だけ)。ダブルクリックで実行します。
cd /d "%~dp0"
where py >nul 2>nul
if errorlevel 1 (
  echo Python が見つかりません。
  echo https://www.python.org/downloads/ から Python 3.10 以上を入れてください。
  echo インストーラの最初の画面で「Add python.exe to PATH」にチェックを入れます。
  pause
  exit /b 1
)
py -3 -m venv .venv || goto :err
call .venv\Scripts\activate.bat
python -m pip install --upgrade pip || goto :err
python -m pip install . || goto :err
echo.
echo 準備ができました。次は「kami-gui.bat」をダブルクリックしてください。
pause
exit /b 0
:err
echo 準備に失敗しました。上のメッセージを確認してください。
pause
exit /b 1
