@echo off
REM ================================================================
REM  Frobozz viewer + Brain analytics  -  ISOLATED COPY
REM  Serves on http://localhost:8791  (your real OP viewer uses 8765,
REM  so both can run at once and this can never break the original).
REM  Reads the ANONYMIZED demo graph in ..\data_demo  -  never touches the originals.
REM ================================================================
cd /d "%~dp0"
echo.
echo   Starting isolated Frobozz + Brain viewer ...
echo   When it says "Server running", open:  http://localhost:8791
echo   (Press Ctrl+C in this window to stop.)
echo.
py brain_graphapi.py "%~dp0..\data_demo"
pause
