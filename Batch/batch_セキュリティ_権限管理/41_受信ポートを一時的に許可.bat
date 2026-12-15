@echo off
chcp 65001 >nul
setlocal
net session >nul 2>&1
if errorlevel 1 echo 管理者として実行してください。 & exit /b 1
set /p "PORT=TCPポート番号: "
set /p "NAME=ルール名: "
if "%NAME%"=="" set "NAME=Temporary TCP %PORT%"
set "CONFIRM="
set /p "CONFIRM=一時ルールを作成する場合は ALLOW と入力: "
if /i not "%CONFIRM%"=="ALLOW" exit /b 0
netsh advfirewall firewall add rule name="%NAME%" dir=in action=allow protocol=TCP localport=%PORT%
pause
