@echo off
chcp 65001 >nul
setlocal
set /p "HOST=POP3ホスト名またはIP: "
set /p "PORT=ポート（110または995）: "
if "%PORT%"=="" set "PORT=995"
powershell -NoProfile -Command "$r=Test-NetConnection -ComputerName '%HOST%' -Port %PORT%; $r | Format-List"
pause
