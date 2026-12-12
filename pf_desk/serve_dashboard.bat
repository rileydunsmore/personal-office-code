@echo off
rem Serves ONLY the 40_Dashboard folder on your home network, so your partner can open it.
rem Leave this window open while sharing; close it to stop. Windows may ask to allow Python
rem through the firewall: allow it for Private networks only.
set DASH=%~dp0..\..\40_Dashboard
for /f "tokens=2 delims=:" %%a in ('ipconfig ^| findstr /c:"IPv4"') do set IP=%%a
echo.
echo Household dashboard is live:
echo   On this PC:            http://localhost:8000
echo   On your home Wi-Fi:    http://%IP: =%:8000   (or http://%COMPUTERNAME%:8000)
echo.
py -m http.server 8000 --directory "%DASH%"
