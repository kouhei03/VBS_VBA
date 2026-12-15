@echo off
chcp 65001 >nul
setlocal
net session >nul 2>&1
if errorlevel 1 echo 管理者として実行してください。 & exit /b 1
echo ネットワークをリセットすると再起動または再接続が必要になる場合があります。
set "CONFIRM="
set /p "CONFIRM=リセット画面を開く場合は RESET と入力: "
if /i not "%CONFIRM%"=="RESET" exit /b 0
start ms-settings:network-status
start ms-settings:network-reset
