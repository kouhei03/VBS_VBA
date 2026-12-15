@echo off
chcp 65001 >nul
setlocal
set /p "FILE=開くファイルのフルパス: "
if "%FILE%"=="" exit /b 1
if not exist "%FILE%" echo ファイルが見つかりません。 & exit /b 1
start "" "%FILE%"
echo 関連付けられたアプリで開きました。
pause
