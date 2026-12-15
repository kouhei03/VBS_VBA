@echo off
chcp 65001 >nul
setlocal
set /p "APP=起動するアプリの exe パス: "
set /p "PROFILE=環境プロファイル名（DEV/TEST/PROD）: "
set /p "VALUE=設定値（空欄可）: "
if not exist "%APP%" echo アプリが見つかりません。 & exit /b 1
set "APP_PROFILE=%PROFILE%"
set "APP_PROFILE_VALUE=%VALUE%"
start "" "%APP%"
echo APP_PROFILE=%APP_PROFILE% を適用して起動しました。
pause
