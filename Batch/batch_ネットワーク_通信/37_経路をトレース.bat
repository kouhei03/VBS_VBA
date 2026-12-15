@echo off
chcp 65001 >nul
setlocal
set /p "HOST=ホスト名またはIP: "
if "%HOST%"=="" exit /b 1
tracert -d "%HOST%"
pause
