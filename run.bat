@echo off
set "NO_BROWSER=0"
for %%A in (%*) do (
    if /I "%%~A"=="-NoBrowser" set "NO_BROWSER=1"
)
cd /d "%~dp0"
echo ============================================================
echo  Melbourne VCE High School Explorer & Analyser
echo ============================================================
echo.
echo [1/2] Collecting latest VCAA, DataVic, Fees, and Rating data...
powershell -NoProfile -ExecutionPolicy Bypass -File ".\collect_schools.ps1" -DeepEnrichTop 80
if errorlevel 1 (
    echo.
    echo [ERROR] Data collection encountered an issue. Check output above.
    if "%NO_BROWSER%"=="0" pause
    exit /b 1
)
echo.
if "%NO_BROWSER%"=="1" (
    echo [2/2] Scheduled refresh complete. Browser opening skipped.
) else (
    echo [2/2] Opening interactive dashboard in your default browser...
    start "" "%~dp0dashboard.html"
)
echo Done! Excel-ready CSV saved at: "%~dp0data\schools.csv"
