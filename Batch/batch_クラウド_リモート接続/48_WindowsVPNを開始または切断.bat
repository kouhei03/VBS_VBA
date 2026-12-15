@echo off
chcp 65001 >nul
setlocal
set /p "PROFILE=Windows VPN接続名: "
if "%PROFILE%"=="" exit /b 1
echo 1: 接続
echo 2: 切断
set /p "ACTION=操作を選択 (1-2): "
if "%ACTION%"=="1" rasdial "%PROFILE%"
if "%ACTION%"=="2" rasdial "%PROFILE%" /disconnect
pause
