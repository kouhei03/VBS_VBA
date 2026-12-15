@echo off
chcp 65001 >nul
setlocal
set /p "APP=起動するアプリの exe パス: "
set /p "DELAY=遅延秒数: "
if not exist "%APP%" echo アプリが見つかりません。 & exit /b 1
set /a WAIT=%DELAY% 2>nul
if %WAIT% LSS 0 set /a WAIT=0
echo %WAIT% 秒待機します。
timeout /t %WAIT% /nobreak >nul
start "" "%APP%"
pause
