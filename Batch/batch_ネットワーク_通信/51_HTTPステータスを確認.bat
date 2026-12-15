@echo off
chcp 65001 >nul
setlocal
set /p "URL=HTTPまたはHTTPS URL: "
if "%URL%"=="" exit /b 1
curl -s -o nul -w "HTTP %%{http_code} / Time %%{time_total}s / IP %%{remote_ip}\n" -L "%URL%"
pause
