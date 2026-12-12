@echo off
rem Rebuilds budget actuals and the dashboard data from the ledger.
rem Run after editing Household_Ledger.xlsx, Net_Worth.xlsx or the budget Plan tab (close them first).
cd /d "%~dp0"
py desk.py refresh "%~dp0..\.."
if errorlevel 1 (
  echo.
  echo Refresh failed. If it says "No module named openpyxl", run:  py -m pip install openpyxl
)
pause
