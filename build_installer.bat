@echo off
setlocal

echo ==========================================
echo       JalaliDateDiff Installer Builder
echo ==========================================
echo.

REM Check whether the application executable exists
if not exist "dist\JalaliDateDiff.exe" (
    echo ERROR: dist\JalaliDateDiff.exe was not found.
    echo Please run build_exe.bat first.
    pause
    exit /b 1
)

REM Locate Inno Setup Compiler
set "ISCC=C:\Program Files\Inno Setup 7\ISCC.exe"

if not exist "%ISCC%" (
    echo ERROR: Inno Setup 7 compiler was not found.
    echo Expected location:
    echo %ISCC%
    pause
    exit /b 1
)

echo Inno Setup 7 found.
echo Building installer...
echo.

REM Compile installer
"%ISCC%" "JalaliDateDiff.iss"

if errorlevel 1 (
    echo.
    echo ERROR: Installer compilation failed.
    pause
    exit /b 1
)

echo.
echo ==========================================
echo Installer created successfully!
echo Location: installer_output\JalaliDateDiff-Setup.exe
echo ==========================================
pause
