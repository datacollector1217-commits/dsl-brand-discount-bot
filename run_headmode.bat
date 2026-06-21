@echo off
setlocal enabledelayedexpansion

echo ==========================================================
2: echo   Ekway Discount Report Automation - VISIBLE HEADMODE RUN
3: echo ==========================================================
4: echo.
5: echo This script will open a VISIBLE Google Chrome window to
6: echo download raw sales and credit notes data, and then open
7: echo the VISIBLE Microsoft Excel application on your screen to
8: echo perform returns deductions, VLOOKUP checks, row transfers,
9: echo and spreadsheet cell formatting live before your eyes!
10: echo.
11: 
12: :: Define the master source directory of the project
13: set "SOURCE_DIR=c:\Users\USER\Desktop\BRAND DISCOUNT BOT"
14: set "CURRENT_DIR=%~dp0"
15: 
16: cd /d "%CURRENT_DIR%"
17: 
18: echo Cleaning previous processed files...
19: if exist "Ekway Sales Details Processed.xlsx" del "Ekway Sales Details Processed.xlsx"
20: if exist "Ekway Credit Notes Details Processed.xlsx" del "Ekway Credit Notes Details Processed.xlsx"
21: if exist "EKWAY - BRANDWISE DISCOUNT REPORT - *.xlsx" del "EKWAY - BRANDWISE DISCOUNT REPORT - *.xlsx"
22: echo.
23: 
24: echo Headmode Pipeline Run Started: %DATE% %TIME%
25: echo ==========================================================
26: echo.
27: echo [1/1] Running Visible Pipeline (Chrome + Desktop Excel)...
28: python "headmode_bot.py"
29: echo.
30: 
31: echo ==========================================================
32: echo   Headmode Pipeline Run Finished: %DATE% %TIME%
33: echo ==========================================================
34: pause
