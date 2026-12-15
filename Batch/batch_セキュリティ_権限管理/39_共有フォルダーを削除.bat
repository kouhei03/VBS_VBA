@echo off
chcp 65001 >nul
setlocal
net session >nul 2>&1
if errorlevel 1 echo 管理者として実行してください。 & exit /b 1
set /p "SHARE=共有名: "
if "%SHARE%"=="" exit /b 1
set "CONFIRM="
set /p "CONFIRM=共有を削除する場合は REMOVE と入力: "
if /i not "%CONFIRM%"=="REMOVE" exit /b 0
net share "%SHARE%" /delete
pause
