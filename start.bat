@echo off
title Vehicle Log
cd /d "%~dp0"
if exist ".venv\ready.txt" goto run
echo First-time setup, internet connection required...
py -3 -m venv .venv
if errorlevel 1 goto nopython
".venv\Scripts\python.exe" -m pip install -r requirements.txt
if errorlevel 1 goto failed
echo ready> ".venv\ready.txt"
:run
".venv\Scripts\python.exe" app.py
echo.
echo The app has stopped. Check the error above.
pause
exit /b
:nopython
echo.
echo Python was not found. Install Python 3 from python.org and try again.
pause
exit /b
:failed
echo.
echo Packages could not be downloaded. Check the internet connection and try again.
pause
