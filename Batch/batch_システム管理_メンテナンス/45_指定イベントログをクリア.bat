@echo off
chcp 65001 >nul
setlocal
net session >nul 2>&1
if errorlevel 1 echo 管理者として実行してください。 & exit /b 1
set /p "LOG=イベントログ名（例: Application）: "
if "%LOG%"=="" exit /b 1
set "CONFIRM="
set /p "CONFIRM=クリアする場合は CLEAR と入力: "
if /i not "%CONFIRM%"=="CLEAR" exit /b 0
wevtutil cl "%LOG%"
pause
