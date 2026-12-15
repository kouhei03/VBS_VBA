@echo off
chcp 65001 >nul
setlocal
net session >nul 2>&1
if errorlevel 1 echo 管理者として実行してください。 & exit /b 1
set /p "USER_NAME=ユーザー名: "
set /p "DAYS=期限日数（例: 90）: "
if "%USER_NAME%"=="" exit /b 1
net accounts /maxpwage:%DAYS%
pause
