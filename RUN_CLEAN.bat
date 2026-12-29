@echo off
REM ===========================================================================
REM  Launch Frobozz Brain Analytics with a GUARANTEED-clean start.
REM
REM  The #1 cause of "my changes don't show" was a STALE server still holding
REM  port 8766 from a previous run: a newly launched .exe could not take the
REM  port, so the browser kept hitting the OLD server (old code) with a cached
REM  page.  This kills any old instance first, then launches the current build.
REM
REM  Just double-click this file instead of the .exe.
REM ===========================================================================
setlocal
cd /d "%~dp0"

echo Closing any running Frobozz servers (freeing port 8766)...
taskkill /F /IM FrobozzBrainAnalytics.exe >nul 2>&1
REM give Windows a moment to release the port
ping -n 2 127.0.0.1 >nul

if not exist "dist\FrobozzBrainAnalytics.exe" (
    echo.
    echo  ERROR: dist\FrobozzBrainAnalytics.exe not found next to this .bat.
    echo  Build it first with build_brain_exe.bat, or move this .bat beside dist\.
    echo.
    pause
    exit /b 1
)

echo Launching the current build...
echo.
echo   IMPORTANT: after the menu opens, choose 3 (run offline), then 4 (viewer).
echo   Then in the browser press Ctrl+Shift+R once (or use an Incognito window)
echo   so no old cached page is shown.  The header should read "build GRAPHCHAIN".
echo.
"dist\FrobozzBrainAnalytics.exe"
