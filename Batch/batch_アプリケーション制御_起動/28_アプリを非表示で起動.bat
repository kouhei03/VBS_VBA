@echo off
chcp 65001 >nul
setlocal
set /p "APP=起動するアプリの exe パスまたはコマンド: "
if "%APP%"=="" exit /b 1
where "%APP%" >nul 2>&1
if errorlevel 1 if not exist "%APP%" echo アプリが見つかりません。 & exit /b 1
start "" /b "%APP%"
echo 非表示起動を要求しました。
pause
