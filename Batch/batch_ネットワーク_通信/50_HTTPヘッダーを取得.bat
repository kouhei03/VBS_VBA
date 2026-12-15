@echo off
chcp 65001 >nul
setlocal
set /p "URL=HTTPまたはHTTPS URL: "
if "%URL%"=="" exit /b 1
curl -I -L "%URL%"
pause
