@echo off
setlocal
cd /d "%~dp0"
if not exist ".venv-dt\Scripts\python.exe" (
    py -3.12 -m venv .venv-dt || exit /b 1
)
set "PY=.venv-dt\Scripts\python.exe"
"%PY%" -m pip install -r requirements-desktop.txt || exit /b 1
"%PY%" -m unittest discover -s tests -p test_desktop.py || exit /b 1
"%PY%" -m PyInstaller --clean --noconfirm --windowed --onefile --name DT-Automation-v3 desktop.py || exit /b 1
echo Selesai: dist\DT-Automation-v3.exe
