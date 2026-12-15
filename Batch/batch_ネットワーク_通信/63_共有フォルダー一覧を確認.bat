@echo off
chcp 65001 >nul
setlocal
set /p "HOST=リモートホスト名またはIP: "
if "%HOST%"=="" exit /b 1
net view "\\%HOST%"
pause
