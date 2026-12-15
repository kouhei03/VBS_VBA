@echo off
chcp 65001 >nul
setlocal
where aws >nul 2>&1
if errorlevel 1 echo AWS CLIが必要です。 & exit /b 1
set /p "INSTANCE=EC2インスタンスID: "
set /p "REGION=リージョン: "
if "%INSTANCE%"=="" exit /b 1
aws ssm start-session --target "%INSTANCE%" --region "%REGION%"
pause
