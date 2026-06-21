@echo off
setlocal enabledelayedexpansion

echo ===================================================
echo   Ekway Discount Report and GRN Automation Pipeline
echo ===================================================
echo.

:: Define the master source directory of the project
set "SOURCE_DIR=c:\Users\USER\Desktop\BRAND DISCOUNT BOT"
:: Keep track of where this batch file is currently located
set "CURRENT_DIR=%~dp0"

:: Remove trailing slash from CURRENT_DIR for comparison
set "CLEAN_CURRENT_DIR=%CURRENT_DIR%"
if "%CLEAN_CURRENT_DIR:~-1%"=="\" set "CLEAN_CURRENT_DIR=%CLEAN_CURRENT_DIR:~0,-1%"

:: Check if we are running in the source directory
set "IS_SOURCE=0"
if /i "%CLEAN_CURRENT_DIR%"=="%SOURCE_DIR%" set "IS_SOURCE=1"

:: If the batch file is run from a different directory and the scripts do not exist,
:: automatically set up the folder structure and copy the code files.
if "%IS_SOURCE%"=="0" (
    if not exist "%CURRENT_DIR%Run Headmode on Browser\main.py" (
        echo Setting up necessary folders and copying code to the current location...
        echo Current Location: %CURRENT_DIR%
        echo.
        :: Copy Python scripts from source
        if exist "%SOURCE_DIR%\fully_automated_bot.py" (
            copy /y "%SOURCE_DIR%\fully_automated_bot.py" "%CURRENT_DIR%"
        )
        if exist "%SOURCE_DIR%\requirements.txt" (
            copy /y "%SOURCE_DIR%\requirements.txt" "%CURRENT_DIR%"
        )
        if exist "%SOURCE_DIR%\Study Material\Process.txt" (
            copy /y "%SOURCE_DIR%\Study Material\Process.txt" "%CURRENT_DIR%Study Material\"
        )
        if exist "%SOURCE_DIR%\Study Material\process_documentation.md" (
            copy /y "%SOURCE_DIR%\Study Material\process_documentation.md" "%CURRENT_DIR%Study Material\"
        )
        if exist "%SOURCE_DIR%\Study Material\EKWAY - BRANDWISE DISCOUNT REPORT - MAY 2026.xlsx" (
            copy /y "%SOURCE_DIR%\Study Material\EKWAY - BRANDWISE DISCOUNT REPORT - MAY 2026.xlsx" "%CURRENT_DIR%Study Material\"
        )
        echo Setup complete.
        echo.
    )
)

:: Change working directory to the current batch file location
cd /d "%CURRENT_DIR%"

echo Cleaning previous processed files...
if exist "Ekway Sales Details Processed.xlsx" del "Ekway Sales Details Processed.xlsx"
if exist "Ekway Credit Notes Details Processed.xlsx" del "Ekway Credit Notes Details Processed.xlsx"
if exist "EKWAY - BRANDWISE DISCOUNT REPORT - *.xlsx" del "EKWAY - BRANDWISE DISCOUNT REPORT - *.xlsx"
echo.

echo Pipeline Run Started: %DATE% %TIME%
echo ===================================================
echo.
echo [1/1] Running End-to-End Pipeline (Download and Process)...
python "fully_automated_bot.py"
echo.

echo ===================================================
echo   Pipeline Run Finished: %DATE% %TIME%
echo ===================================================
pause
