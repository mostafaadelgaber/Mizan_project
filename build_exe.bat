@echo off
REM Builds dist\Mizan.exe with the icon Icon.ico (Windows, Python 3.10+).
cd /d "%~dp0"
if not exist Icon.ico (
    echo Icon.ico was not found next to this file.
    pause & exit /b 1
)
python -m pip install --upgrade pip
python -m pip install -r requirements.txt pyinstaller
if errorlevel 1 (echo Dependency installation failed. & pause & exit /b 1)
python -m PyInstaller --noconfirm --clean Mizan.spec
if errorlevel 1 (echo Build failed. & pause & exit /b 1)
echo.
echo Done: dist\Mizan.exe
pause
