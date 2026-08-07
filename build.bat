@echo off
REM build.bat - helper to create a venv, install deps, and build a single-file EXE with PyInstaller
SETLOCAL
if "%~1"=="clean" (
    echo Cleaning previous builds...
    rmdir /s /q dist build __pycache__ || echo Nothing to clean
    del /q /f MailMergeApp.spec 2>nul || echo
    goto :eof
)

REM Create venv
python -m venv .venv
call .venv\Scripts\activate
python -m pip install --upgrade pip
pip install -r requirements.txt

REM Build with PyInstaller (includes templates folder). Adjust --icon if you have an .ico file.
pyinstaller --onefile --windowed --hidden-import=pkg_resources.py2_warn --add-data "templates;templates" mailmerge_app_html.py

echo Build complete. Output EXE is in the dist folder.
pause
