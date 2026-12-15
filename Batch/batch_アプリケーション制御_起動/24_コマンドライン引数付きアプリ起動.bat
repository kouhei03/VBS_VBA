@echo off
chcp 65001 >nul
setlocal
set /p "APP=起動するアプリの exe パス: "
set /p "ARGS=コマンドライン引数: "
if "%APP%"=="" exit /b 1
if not exist "%APP%" echo アプリが見つかりません。 & exit /b 1
start "" "%APP%" %ARGS%
echo 引数付き起動を要求しました。
pause
