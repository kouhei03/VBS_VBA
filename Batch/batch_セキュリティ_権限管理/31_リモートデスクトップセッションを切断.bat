@echo off
chcp 65001 >nul
setlocal
net session >nul 2>&1
if errorlevel 1 echo 管理者として実行してください。 & exit /b 1
set /p "SESSION=セッションID: "
if "%SESSION%"=="" exit /b 1
set "CONFIRM="
set /p "CONFIRM=切断する場合は DISCONNECT と入力: "
if /i not "%CONFIRM%"=="DISCONNECT" exit /b 0
rwinsta %SESSION%
pause
