@echo off
chcp 65001 >nul
setlocal
set /p "URL=API URL: "
set /p "HEADER=Authorizationヘッダー（例: Bearer xxx）: "
if "%URL%"=="" exit /b 1
curl -H "Authorization: %HEADER%" "%URL%"
pause
