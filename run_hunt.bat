@echo off
rem Runs hunt_all.py from this folder and keeps a log.
rem If a company gets stuck, hunt_all skips it and exits with code 3: this restarts it (up to 30 times).
cd /d "%~dp0"
set tries=0
:again
python hunt_all.py %* >> hunt_log.txt 2>&1
if errorlevel 4 goto end
if errorlevel 3 (
  set /a tries+=1
  if %tries% lss 30 goto again
)
:end
