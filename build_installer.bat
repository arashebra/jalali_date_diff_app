\
@echo off
setlocal
cd /d "%~dp0"

if not exist "dist\JalaliDateDiff.exe" (
    echo EXE not found. Run build_exe.bat first.
    pause
    exit /b 1
)

set "ISCC="
if exist "%ProgramFiles(x86)%\Inno Setup 6\ISCC.exe" set "ISCC=%ProgramFiles(x86)%\Inno Setup 6\ISCC.exe"
if exist "%ProgramFiles%\Inno Setup 6\ISCC.exe" set "ISCC=%ProgramFiles%\Inno Setup 6\ISCC.exe"

if "%ISCC%"=="" (
    echo Inno Setup 6 was not found.
    echo Install it from https://jrsoftware.org/isdl.php
    pause
    exit /b 1
)

"%ISCC%" JalaliDateDiff.iss
if errorlevel 1 (
    echo Installer build failed.
    pause
    exit /b 1
)

echo.
echo Installer created:
echo installer_output\JalaliDateDiff-Setup.exe
pause
