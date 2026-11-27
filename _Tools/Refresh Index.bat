@echo off
cd /d "%~dp0"
"%LOCALAPPDATA%\Programs\Python\Python313\python.exe" build_index.py
pause
