@echo off
setlocal

set "REPO=%~dp0"
set "LOG=%REPO%refresh.log"

cd /d "%REPO%" >>"%LOG%" 2>&1 || exit /b 1
echo ============================================================ >>"%LOG%"
echo Refresh started: %DATE% %TIME% >>"%LOG%"

git rev-parse --is-inside-work-tree >>"%LOG%" 2>&1
if errorlevel 1 (
    echo [ERROR] This folder is not a Git repository. >>"%LOG%"
    exit /b 1
)

git fetch origin main >>"%LOG%" 2>&1
if errorlevel 1 (
    echo [ERROR] Could not fetch origin/main. Check network and Git credentials. >>"%LOG%"
    exit /b 1
)

git pull --rebase origin main >>"%LOG%" 2>&1
if errorlevel 1 (
    echo [ERROR] Could not rebase with origin/main. Resolve repository conflicts first. >>"%LOG%"
    exit /b 1
)

call "%REPO%run.bat" -NoBrowser >>"%LOG%" 2>&1
if errorlevel 1 (
    echo [ERROR] Data collection failed. >>"%LOG%"
    exit /b 1
)

git add -- data/schools.csv data/schools.json data/schools_bundle.js data/zones_melbourne.geojson >>"%LOG%" 2>&1
git diff --cached --quiet -- data/schools.csv data/schools.json data/schools_bundle.js data/zones_melbourne.geojson
if not errorlevel 1 (
    echo No dashboard data changes detected. >>"%LOG%"
    echo Refresh finished: %DATE% %TIME% >>"%LOG%"
    exit /b 0
)

git diff --cached --stat -- data/schools.csv data/schools.json data/schools_bundle.js data/zones_melbourne.geojson >>"%LOG%" 2>&1
git commit -m "Refresh VCE school dashboard data" >>"%LOG%" 2>&1
if errorlevel 1 (
    echo [ERROR] Could not create the Git commit. >>"%LOG%"
    exit /b 1
)

git pull --rebase origin main >>"%LOG%" 2>&1
if errorlevel 1 (
    echo [ERROR] Could not rebase the refresh commit with origin/main. >>"%LOG%"
    exit /b 1
)

git push origin main >>"%LOG%" 2>&1
if errorlevel 1 (
    echo [ERROR] Could not push to origin/main. Check permissions and Git credentials. >>"%LOG%"
    exit /b 1
)

echo Data changes committed and pushed to origin/main. >>"%LOG%"
echo Refresh finished: %DATE% %TIME% >>"%LOG%"
exit /b 0
