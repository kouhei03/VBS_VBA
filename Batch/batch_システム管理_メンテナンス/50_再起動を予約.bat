@echo off
chcp 65001 >nul
setlocal
set /p "SECONDS=再起動までの秒数（例: 60）: "
set "CONFIRM="
set /p "CONFIRM=再起動する場合は RESTART と入力: "
if /i not "%CONFIRM%"=="RESTART" exit /b 0
set /a WAIT=%SECONDS% 2>nul
if %WAIT% LSS 0 set /a WAIT=0
shutdown /r /t %WAIT%
