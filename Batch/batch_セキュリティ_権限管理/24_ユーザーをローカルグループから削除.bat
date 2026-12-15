@echo off
chcp 65001 >nul
setlocal
net session >nul 2>&1
if errorlevel 1 echo 管理者として実行してください。 & exit /b 1
set /p "USER_NAME=ユーザー名: "
set /p "GROUP=ローカルグループ名: "
if "%USER_NAME%"=="" exit /b 1
set "CONFIRM="
set /p "CONFIRM=グループから削除する場合は REMOVE と入力: "
if /i not "%CONFIRM%"=="REMOVE" exit /b 0
net localgroup "%GROUP%" "%USER_NAME%" /delete
pause
