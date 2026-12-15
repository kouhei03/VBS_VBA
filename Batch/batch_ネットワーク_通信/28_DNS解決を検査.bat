@echo off
chcp 65001 >nul
setlocal
set /p "HOST=ホスト名またはドメイン: "
if "%HOST%"=="" exit /b 1
nslookup "%HOST%"
powershell -NoProfile -Command "Resolve-DnsName -Name '%HOST%' -ErrorAction SilentlyContinue | Format-Table"
pause
