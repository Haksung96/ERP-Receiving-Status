@echo off
chcp 949 > nul
rem Run ONLY after the Slack post of that very report succeeded: promotes state\pending_state.json to last_state.json.
rem Usage: commit_state.cmd STAMP [--force]     STAMP = the part after the report name, e.g. 20261222_123000
cd /d "%~dp0"
if "%~1"=="" (
  echo [FAIL] usage: commit_state.cmd STAMP
  pause
  exit /b 2
)
py -3 lunch_report.py --commit-state --stamp %*
if errorlevel 1 (
  echo [FAIL] commit
  pause
  exit /b 1
)
echo [OK] state committed
