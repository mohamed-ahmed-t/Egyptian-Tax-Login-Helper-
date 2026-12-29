@echo off
set "PYTHON=python"
cd /d "%~dp0"
%PYTHON% -m pip install playwright openpyxl pillow pyinstaller || goto :fail
%PYTHON% -m PyInstaller --noconfirm --clean --onedir --noconsole --name Egyptian-Tax-Login-Helper main.py || goto :fail
echo Done: dist\Egyptian-Tax-Login-Helper\Egyptian-Tax-Login-Helper.exe
pause
exit /b 0

:fail
echo Build failed, see the messages above.
pause
exit /b 1
