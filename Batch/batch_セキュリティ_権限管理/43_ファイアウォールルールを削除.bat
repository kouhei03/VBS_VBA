@echo off
chcp 65001 >nul
setlocal
net session >nul 2>&1
if errorlevel 1 echo 管理者として実行してください。 & exit /b 1
set /p "NAME=ルール名: "
if "%NAME%"=="" exit /b 1
set "CONFIRM="
set /p "CONFIRM=ルールを削除する場合は DELETE と入力: "
if /i not "%CONFIRM%"=="DELETE" exit /b 0
netsh advfirewall firewall delete rule name="%NAME%"
pause
