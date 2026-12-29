@echo off
cd /d "%~dp0"
echo Checking libraries. The first time needs internet.
python -m pip install -r requirements.txt
if errorlevel 1 goto problem
python app.py
:problem
echo.
echo If you see an error above, copy it and send it for help.
pause
