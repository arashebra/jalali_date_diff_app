\
@echo off
setlocal
cd /d "%~dp0"

echo ==========================================
echo JalaliDateDiff - Build Windows EXE
echo ==========================================

if not exist "venv\Scripts\python.exe" (
    echo.
    echo Virtual environment not found.
    echo First create and activate it, then install requirements:
    echo     virtualenv venv
    echo     venv\Scripts\activate
    echo     pip install -r requirements.txt
    echo.
    pause
    exit /b 1
)

venv\Scripts\python.exe -m PyInstaller --clean --noconfirm --onefile --windowed --name JalaliDateDiff --collect-all jdatetime --collect-all jalali_core jalali_date_diff_app.py
if errorlevel 1 (
    echo.
    echo EXE build failed. Review the error messages above.
    pause
    exit /b 1
)

echo.
echo Build successful:
echo dist\JalaliDateDiff.exe
pause
