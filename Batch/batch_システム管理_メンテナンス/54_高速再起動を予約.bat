@echo off
chcp 65001 >nul
setlocal
set "CONFIRM="
set /p "CONFIRM=高速再起動する場合は RESTART と入力: "
if /i not "%CONFIRM%"=="RESTART" exit /b 0
shutdown /r /fw /t 30
