@echo off
chcp 65001 >nul
setlocal
net session >nul 2>&1
if errorlevel 1 echo 管理者として実行してください。 & exit /b 1
set /p "PORT=TCPポート番号: "
set /p "NAME=ルール名: "
if "%NAME%"=="" set "NAME=Block TCP %PORT%"
netsh advfirewall firewall add rule name="%NAME%" dir=in action=block protocol=TCP localport=%PORT%
pause
