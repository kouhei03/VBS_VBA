@echo off
chcp 65001 >nul
setlocal
net session >nul 2>&1
if errorlevel 1 echo 管理者として実行してください。 & exit /b 1
set /p "SERVICE=サービス名: "
if "%SERVICE%"=="" exit /b 1
set "CONFIRM="
set /p "CONFIRM=無効化する場合は DISABLE と入力: "
if /i not "%CONFIRM%"=="DISABLE" exit /b 0
sc config "%SERVICE%" start= disabled
pause
