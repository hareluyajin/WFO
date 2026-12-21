@echo off
rem Work-from-office tracker launcher. No admin rights needed.
rem   Double-click            -> opens the clickable calendar (mark leave, fix days)
rem   wfo.cmd report          -> this month in the console
rem   wfo.cmd mark 2026-12-24 Leave "Annual leave"
rem   wfo.cmd state NSW       -> count another state's public holidays
rem   wfo.cmd share           -> WFO-share.zip for colleagues (without your data)
rem   wfo.cmd status | backfill | install | uninstall | help
if "%~1"=="" (
  start "WFO calendar" /min powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0wfo.ps1" calendar
  exit /b 0
)
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0wfo.ps1" %*
if errorlevel 1 pause
