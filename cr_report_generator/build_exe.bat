@echo off
REM ================================================================================
REM CR Report Generator - Automated Build Script
REM ================================================================================

echo ================================================================================
echo CR Report Generator - Automated Build Script
echo ================================================================================
echo.

REM [1/6] Checking Python installation
echo [1/6] Checking Python installation...
python --version
if %errorlevel% neq 0 (
    echo ERROR: Python not found! Install Python 3.9+ and add to PATH.
    pause
    exit /b 1
)
echo.

REM [2/6] Installing PyInstaller
echo [2/6] Installing PyInstaller...
py -m pip install pyinstaller
echo.

REM [3/6] Installing other dependencies
echo [3/6] Installing other dependencies...
if exist requirements.txt (
    py -m pip install -r requirements.txt
) else (
    echo No requirements.txt found - installing core dependencies
    py -m pip install pandas numpy openpyxl requests msal pywin32 xlrd
)
echo.

REM [4/6] Stopping any running instances
echo [4/6] Stopping any running instances...
taskkill /F /IM CR_Report_Generator.exe 2>nul
if %errorlevel% equ 0 (
    echo Previous instance terminated
    timeout /t 2 /nobreak >nul
) else (
    echo No running instances found
)
echo.

REM [5/6] Cleaning previous builds
echo [5/6] Cleaning previous builds...
if exist dist\CR_Report_Generator.exe (
    echo Attempting to delete old executable...
    del /F /Q dist\CR_Report_Generator.exe 2>nul
    if exist dist\CR_Report_Generator.exe (
        echo WARNING: Could not delete existing EXE. It may be locked.
        echo Attempting force cleanup with retry...
        timeout /t 2 /nobreak >nul
        del /F /Q dist\CR_Report_Generator.exe 2>nul
        if exist dist\CR_Report_Generator.exe (
            echo ERROR: EXE is locked. Please:
            echo   1. Close any running instances of CR_Report_Generator.exe
            echo   2. Close any File Explorer windows showing the dist folder
            echo   3. Close any antivirus scan on the file
            echo   4. Try running this script as Administrator
            echo.
            pause
            exit /b 1
        )
    )
    echo Old executable deleted
)

if exist build rmdir /S /Q build
if exist dist rmdir /S /Q dist
echo Previous builds cleaned
echo.

REM [6/6] Building executable with PyInstaller
echo [6/6] Building executable with PyInstaller...
echo This may take 2-5 minutes...
echo.
py -m PyInstaller cr_report_generator.spec

if %errorlevel% neq 0 (
    echo.
    echo ================================================================================
    echo BUILD FAILED!
    echo ================================================================================
    echo Check the error messages above for details.
    pause
    exit /b 1
)

echo.
echo ================================================================================
echo BUILD SUCCESSFUL!
echo ================================================================================
echo.
echo The executable has been created at:
echo   dist\CR_Report_Generator.exe
echo.
echo Next steps:
echo   1. Test the executable: dist\CR_Report_Generator.exe
echo   2. Copy pm_bulk.py to the dist folder
echo   3. Zip the dist folder for distribution
echo.
echo Press any key to open the dist folder...
pause >nul
explorer dist
