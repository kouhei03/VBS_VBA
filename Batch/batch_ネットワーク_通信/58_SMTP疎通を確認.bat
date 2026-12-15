@echo off
chcp 65001 >nul
setlocal
set /p "HOST=SMTPホスト名またはIP: "
set /p "PORT=ポート（25/587/465）: "
if "%PORT%"=="" set "PORT=25"
powershell -NoProfile -Command "$r=Test-NetConnection -ComputerName '%HOST%' -Port %PORT%; $r | Format-List"
pause
