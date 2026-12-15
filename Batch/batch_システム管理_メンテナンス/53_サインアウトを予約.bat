@echo off
chcp 65001 >nul
setlocal
set "CONFIRM="
set /p "CONFIRM=サインアウトする場合は LOGOFF と入力: "
if /i not "%CONFIRM%"=="LOGOFF" exit /b 0
shutdown /l
