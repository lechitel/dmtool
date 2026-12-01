@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo Objects:
dir /b /ad objects
echo.
set /p OBJ=Object ID to reconcile:
py -m dmtool run %OBJ%
echo.
pause
