@echo off
chcp 65001 >nul
setlocal
net session >nul 2>&1
if errorlevel 1 echo 管理者として実行してください。 & exit /b 1
set /p "SERVICE=依存Windowsサービス名: "
set /p "APP=起動するアプリの exe パス: "
if "%SERVICE%"=="" exit /b 1
net start "%SERVICE%"
if errorlevel 1 exit /b 1
if exist "%APP%" start "" "%APP%" else echo アプリが見つかりません。
pause
