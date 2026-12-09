@echo off
rem Build kami.exe (single file) on Windows.  Needs Python 3.10+ ("py" launcher) and internet access once.
rem Result: dist\kami.exe  -- double-click = opens the browser GUI; with arguments = the `kami` command.
chcp 65001 >nul
cd /d "%~dp0\.."
py -3 -m venv .build-venv || goto :err
call .build-venv\Scripts\activate.bat
python -m pip install --upgrade pip || goto :err
python -m pip install ".[exe]" || goto :err
pyinstaller --noconfirm --onefile --name kami --collect-submodules kami_excel packaging\kami_entry.py || goto :err
dist\kami.exe --version || goto :err
echo.
echo OK: dist\kami.exe
exit /b 0
:err
echo ビルドに失敗しました。上のメッセージを確認してください。
exit /b 1
