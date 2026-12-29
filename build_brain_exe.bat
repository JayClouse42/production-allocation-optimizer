@echo off
REM ===========================================================================
REM  Build the Frobozz Brain Analytics single .exe with PyInstaller.
REM
REM  This is the UNIFIED build: the full original viewer PLUS the connectomics
REM  brain toggles.  It is completely separate from the original Frobozz Magic OP
REM  build and never touches those files.
REM
REM  Just double-click this file.  The tree it bundles (already in this folder):
REM      frobozz_brain_app.py     frobozz_brain.spec     build_brain_exe.bat
REM      unified_viewer\ (scripts + graph_viewer.html + offline data + cytoscape)
REM      brain\          (connectomics package)
REM      config\         (always_available_extra.txt)
REM ===========================================================================
setlocal
cd /d "%~dp0"

echo.
echo ===========================================================================
echo  Frobozz Brain Analytics  -  building the unified .exe
echo ===========================================================================

echo.
echo [1/4] Checking Python...
REM Use the "py" launcher, NOT "python": the bare "python" command often hits the
REM Microsoft Store stub. The py launcher points at the real install.
py --version
if errorlevel 1 goto :no_python

echo.
echo [2/4] Installing / updating PyInstaller...
py -m pip install --upgrade pyinstaller
if errorlevel 1 goto :no_pip

echo.
echo [3/4] Building - this takes several minutes and produces a large file...
py -m PyInstaller --noconfirm --clean frobozz_brain.spec
if errorlevel 1 goto :build_failed

echo.
echo [4/4] Done.
echo.
echo   Your single .exe is here:
echo       %cd%\dist\FrobozzBrainAnalytics.exe
echo.
echo   Double-click it to get the menu:
echo       1) Run optimization (LIVE)   2) UNIFIED viewer (8766)   3) OFFLINE
echo   Results write to your local profile: %%USERPROFILE%%\Frobozz Brain Analytics
echo   It runs on port 8766, so it never collides with the original (8765).
echo.
pause
goto :eof

:no_python
echo.
echo  ERROR: the "py" launcher was not found. Install Python 3.12+ from python.org
echo  (the installer adds the "py" launcher automatically), then run this again.
echo  If "py" still fails, the Microsoft Store alias may be intercepting Python:
echo  Settings ^> Apps ^> Advanced app settings ^> App execution aliases ^> turn OFF
echo  python.exe and python3.exe.
pause
exit /b 1

:no_pip
echo.
echo  ERROR: could not install PyInstaller. Pip may be blocked or offline.
pause
exit /b 1

:build_failed
echo.
echo  BUILD FAILED. Scroll up for the first red ERROR or ModuleNotFoundError
echo  and send that line back - it is usually a one-line spec fix.
pause
exit /b 1
