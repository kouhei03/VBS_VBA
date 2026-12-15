@echo off
chcp 65001 >nul
setlocal
set /p "CONTAINER=コンテナー名またはID: "
set "CONFIRM="
set /p "CONFIRM=停止する場合は STOP と入力: "
if /i not "%CONFIRM%"=="STOP" exit /b 0
docker stop "%CONTAINER%"
