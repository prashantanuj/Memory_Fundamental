@echo off
title Update Banking data
set "PY=%LOCALAPPDATA%\Programs\Python\Python313\python.exe"
if not exist "%PY%" set "PY=python"
"%PY%" "%~dp04 Tools\update_banking_all.py" %*
echo.
echo Press any key to close this window.
pause >nul
