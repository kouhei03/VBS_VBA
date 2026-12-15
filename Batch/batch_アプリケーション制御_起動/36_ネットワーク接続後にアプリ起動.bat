@echo off
chcp 65001 >nul
setlocal
set /p "HOST=接続確認するホスト（例: 192.168.1.1）: "
set /p "APP=起動するアプリの exe パス: "
if "%HOST%"=="" exit /b 1
:check
powershell -NoProfile -Command "if(Test-NetConnection -ComputerName '%HOST%' -InformationLevel Quiet -WarningAction SilentlyContinue){exit 0}else{exit 1}"
if errorlevel 1 (timeout /t 5 /nobreak >nul & goto check)
if exist "%APP%" start "" "%APP%" else echo アプリが見つかりません。
pause
