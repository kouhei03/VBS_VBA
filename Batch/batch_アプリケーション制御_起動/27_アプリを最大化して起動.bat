@echo off
chcp 65001 >nul
setlocal
set /p "APP=起動するアプリの exe パス: "
if "%APP%"=="" exit /b 1
if not exist "%APP%" echo アプリが見つかりません。 & exit /b 1
start "" /max "%APP%"
echo 最大化状態で起動要求を送信しました。
pause
