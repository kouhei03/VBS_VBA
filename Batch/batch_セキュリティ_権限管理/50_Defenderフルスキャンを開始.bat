@echo off
chcp 65001 >nul
setlocal
net session >nul 2>&1
if errorlevel 1 echo 管理者として実行してください。 & exit /b 1
set "CONFIRM="
set /p "CONFIRM=フルスキャンを開始する場合は SCAN と入力: "
if /i not "%CONFIRM%"=="SCAN" exit /b 0
MpCmdRun.exe -Scan -ScanType 2
