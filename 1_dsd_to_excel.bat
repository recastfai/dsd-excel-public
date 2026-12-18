@echo off
rem Drag DSD files onto this icon -> Excel next to each file
py -3 "%~dp0src\cli_win.py" to-excel %*
echo.
pause
