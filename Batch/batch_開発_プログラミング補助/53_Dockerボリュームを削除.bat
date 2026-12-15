@echo off
chcp 65001 >nul
setlocal
set /p "VOLUME=ボリューム名: "
set "CONFIRM="
set /p "CONFIRM=削除する場合は REMOVE と入力: "
if /i not "%CONFIRM%"=="REMOVE" exit /b 0
docker volume rm "%VOLUME%"
