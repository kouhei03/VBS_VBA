@echo off
chcp 65001 >nul
setlocal
where az >nul 2>&1
if errorlevel 1 echo Azure CLIが必要です。 & exit /b 1
set /p "GROUP=リソースグループ名: "
set /p "NAME=ExpressRoute回線名: "
if "%GROUP%"=="" exit /b 1
az network express-route show --resource-group "%GROUP%" --name "%NAME%"
az network express-route show --resource-group "%GROUP%" --name "%NAME%" --query circuitProvisioningState
pause
