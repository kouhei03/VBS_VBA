@echo off
chcp 65001 >nul
setlocal
set /p "HOST=IMAPホスト名またはIP: "
set /p "PORT=ポート（143または993）: "
if "%PORT%"=="" set "PORT=993"
powershell -NoProfile -Command "$r=Test-NetConnection -ComputerName '%HOST%' -Port %PORT%; $r | Format-List"
pause
