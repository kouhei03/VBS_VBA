@echo off
chcp 65001 >nul
setlocal
set /p "APP=起動するアプリの exe パス: "
set /p "LOG=標準出力を保存するログパス: "
if "%APP%"=="" exit /b 1
if not exist "%APP%" echo アプリが見つかりません。 & exit /b 1
if "%LOG%"=="" set "LOG=%TEMP%\app_launch.log"
start "" cmd /c ""%APP%" >>"%LOG%" 2>&1"
echo 標準出力とエラーを保存します: %LOG%
pause
