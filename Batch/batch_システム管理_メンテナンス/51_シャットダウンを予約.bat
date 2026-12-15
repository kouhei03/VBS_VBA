@echo off
chcp 65001 >nul
setlocal
set /p "SECONDS=シャットダウンまでの秒数: "
set "CONFIRM="
set /p "CONFIRM=シャットダウンする場合は SHUTDOWN と入力: "
if /i not "%CONFIRM%"=="SHUTDOWN" exit /b 0
set /a WAIT=%SECONDS% 2>nul
if %WAIT% LSS 0 set /a WAIT=0
shutdown /s /t %WAIT%
