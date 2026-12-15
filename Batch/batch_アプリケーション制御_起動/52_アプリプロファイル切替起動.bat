@echo off
chcp 65001 >nul
setlocal
set /p "APP=起動するアプリの exe パス: "
set /p "PROFILE=プロファイル名またはパス: "
set /p "OPTION=アプリ固有の起動オプション: "
if not exist "%APP%" echo アプリが見つかりません。 & exit /b 1
start "" "%APP%" --profile="%PROFILE%" %OPTION%
echo プロファイルを指定して起動しました。
pause
