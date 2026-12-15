@echo off
chcp 65001 >nul
setlocal
set /p "PROCESS=終了するプロセス名（.exe なし）: "
if "%PROCESS%"=="" exit /b 1
set "CONFIRM="
set /p "CONFIRM=終了する場合は CLOSE と入力: "
if /i not "%CONFIRM%"=="CLOSE" exit /b 0
taskkill /T /F /IM "%PROCESS%.exe"
pause
