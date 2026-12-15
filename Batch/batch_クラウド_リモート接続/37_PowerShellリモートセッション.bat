@echo off
chcp 65001 >nul
setlocal
set /p "HOST=リモートホスト名またはIP: "
if "%HOST%"=="" exit /b 1
powershell -NoProfile -Command "Enter-PSSession -ComputerName '%HOST%'"
