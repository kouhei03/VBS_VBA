@echo off
chcp 65001 >nul
setlocal
set "CONFIRM="
set /p "CONFIRM=再起動後に診断する場合は MEMORY と入力: "
if /i not "%CONFIRM%"=="MEMORY" exit /b 0
mdsched.exe
