@echo off
chcp 65001 >nul
setlocal
where az >nul 2>&1
if errorlevel 1 echo Azure CLIが必要です。 & exit /b 1
set /p "SERVER=Arc接続済みサーバー名: "
set /p "RG=リソースグループ名: "
if "%SERVER%"=="" exit /b 1
az connectedmachine show --resource-group "%RG%" --name "%SERVER%"
pause
