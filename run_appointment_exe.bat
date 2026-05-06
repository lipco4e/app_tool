@echo off
echo ===========================================
echo   APPOINTMENT CREATION TOOL
echo ===========================================
echo.

REM Run the compiled executable from the dist folder
"%~dp0dist\appointment_tool.exe" %*

REM Pause to see any messages
pause
