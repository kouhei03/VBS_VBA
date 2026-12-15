@echo off
chcp 65001 >nul
setlocal
where aws >nul 2>&1
if errorlevel 1 echo AWS CLIが必要です。 & exit /b 1
set /p "REGION=リージョン（例: ap-northeast-1）: "
start "" "https://console.aws.amazon.com/cloudshell/home?region=%REGION%"
