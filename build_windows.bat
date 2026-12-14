@echo off
cd /d "%~dp0"
py -3 -m venv .venv || goto fail
call .venv\Scripts\activate.bat || goto fail
python -m pip install -r requirements.txt pyinstaller || goto fail
python -m PyInstaller --clean --noconfirm --onefile --windowed --name GSP2_Headcount main.py || goto fail
echo EXE: dist\GSP2_Headcount.exe
pause
exit /b 0
:fail
echo Build failed.
pause
exit /b 1
