@echo off
cd /d "%~dp0"
python -m pip install playwright openpyxl pillow pyinstaller || goto :fail
python -m PyInstaller --onefile --noconsole --name AutoLogin app.py || goto :fail
echo Done: dist\AutoLogin.exe
pause
exit /b 0
:fail
echo Build failed, see the messages above.
pause
exit /b 1
