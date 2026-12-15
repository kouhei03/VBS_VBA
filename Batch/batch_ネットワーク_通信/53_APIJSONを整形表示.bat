@echo off
chcp 65001 >nul
setlocal
set /p "URL=API URL: "
if "%URL%"=="" exit /b 1
powershell -NoProfile -Command "$r=Invoke-RestMethod -Uri '%URL%' -TimeoutSec 30; $r | ConvertTo-Json -Depth 10"
pause
