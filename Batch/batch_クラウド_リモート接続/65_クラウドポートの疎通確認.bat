@echo off
chcp 65001 >nul
setlocal
set /p "HOST=ホスト名またはIP: "
set /p "PORT=ポート番号: "
if "%HOST%"=="" exit /b 1
powershell -NoProfile -Command "$r=Test-NetConnection -ComputerName '%HOST%' -Port %PORT%; $r | Format-List"
pause
