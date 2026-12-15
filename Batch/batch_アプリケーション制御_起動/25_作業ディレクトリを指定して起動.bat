@echo off
chcp 65001 >nul
setlocal
set /p "APP=起動するアプリの exe パス: "
set /p "WORKDIR=作業ディレクトリ: "
if "%APP%"=="" exit /b 1
if not exist "%APP%" echo アプリが見つかりません。 & exit /b 1
if not exist "%WORKDIR%\*" echo 作業ディレクトリが見つかりません。 & exit /b 1
start "" /D "%WORKDIR%" "%APP%"
echo 指定ディレクトリで起動しました。
pause
