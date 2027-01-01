@echo off
title Update NBFC data
set "PY=%LOCALAPPDATA%\Programs\Python\Python313\python.exe"
if not exist "%PY%" set "PY=python"
"%PY%" "%~dp04 Tools\update_nbfc_all.py" %*
echo.
echo Press any key to close this window.
pause >nul
