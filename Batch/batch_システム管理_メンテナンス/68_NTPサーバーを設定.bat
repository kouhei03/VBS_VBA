@echo off
chcp 65001 >nul
setlocal
net session >nul 2>&1
if errorlevel 1 echo 管理者として実行してください。 & exit /b 1
set /p "NTP=タイムサーバー名またはIP: "
if "%NTP%"=="" exit /b 1
net time /setsntp:"%NTP%"
w32tm /resync
pause
