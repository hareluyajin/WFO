@echo off
rem First-time setup for the work-from-office tracker. No admin rights needed.
rem Asks which state you work in, finds past office days in the Windows logs,
rem checks for new ones automatically, and adds "WFO Calendar" to the Start menu.
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0wfo.ps1" install %*
echo.
pause
