@echo off
rem Drag edited Excel files onto this icon -> <name>_edited.dsd
py -3 "%~dp0src\cli_win.py" to-dsd %*
echo.
pause
