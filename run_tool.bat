@echo off
echo ===========================================
echo   APPOINTMENT CREATION TOOL
echo ===========================================

REM Navigate to script directory
cd /d %~dp0

REM Activate virtual environment and run the tool
call venv\Scripts\activate.bat
python appointment_tool.py

REM Keep window open to see output
pause
