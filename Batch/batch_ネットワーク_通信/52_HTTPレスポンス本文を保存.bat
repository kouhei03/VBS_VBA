@echo off
chcp 65001 >nul
setlocal
set /p "URL=HTTPまたはHTTPS URL: "
set "OUT=%USERPROFILE%\Desktop\http_response.txt"
if "%URL%"=="" exit /b 1
curl -L -D "%OUT%.headers" -o "%OUT%" "%URL%"
echo 本文: %OUT%
echo ヘッダー: %OUT%.headers
pause
