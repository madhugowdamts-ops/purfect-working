@echo off
cd /d "%~dp0"
python "OutlookMaster_v2.py"
if %errorlevel% neq 0 (
    echo.
    echo ERROR: Could not run the tool.
    echo Make sure Python is installed and OutlookMaster_v2.py is in the same folder.
    pause
)
