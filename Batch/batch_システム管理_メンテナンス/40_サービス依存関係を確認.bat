@echo off
chcp 65001 >nul
setlocal
set /p "SERVICE=サービス名: "
if "%SERVICE%"=="" exit /b 1
sc qc "%SERVICE%"
sc enumdepend "%SERVICE%"
pause
