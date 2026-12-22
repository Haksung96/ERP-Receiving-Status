@echo off
chcp 949 > nul
rem Usage: run_receipt.cmd 2026-10-01 2026-12-21 [Emp] [PjtNo]
rem K-System tab (PO item list) must be open. Do not touch mouse or keyboard while it runs.
setlocal
cd /d "%~dp0"
if "%~2"=="" (
  echo Usage: run_receipt.cmd FROM TO [Emp] [PjtNo]
  exit /b 1
)
powershell -NoProfile -ExecutionPolicy Bypass -File export_po_items.ps1 -From %1 -To %2 -Emp "%~3" -PjtNo "%~4"
if errorlevel 1 (
  echo [FAIL] export
  pause
  exit /b 1
)
for /f "delims=" %%f in ('dir /b /o-d "%~dp0input\*.xlsx"') do (
  py -3 receipt_status.py "%~dp0input\%%f"
  goto :done
)
:done
pause
