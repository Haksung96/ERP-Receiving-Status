@echo off
chcp 949 > nul
rem One-click lunch runner. Do not touch the mouse or keyboard while it runs.
rem Add -NoLock to keep the PC unlocked (testing):  run_lunch.cmd -NoLock
setlocal
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0run_lunch.ps1" %*
set RC=%errorlevel%
if not "%~1"=="" pause
exit /b %RC%
