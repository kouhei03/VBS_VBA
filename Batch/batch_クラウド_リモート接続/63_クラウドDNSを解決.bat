@echo off
chcp 65001 >nul
setlocal
set /p "HOST=DNSホスト名: "
if "%HOST%"=="" exit /b 1
nslookup "%HOST%"
pause
