@echo off
chcp 65001 >nul
setlocal
where az >nul 2>&1
if errorlevel 1 echo Azure CLIが必要です。 & exit /b 1
set /p "RG=リソースグループ名: "
set /p "BASTION=Bastion名: "
set /p "TARGET=ターゲットVM名またはリソースID: "
az network bastion ssh --resource-group "%RG%" --name "%BASTION%" --target-resource-id "%TARGET%"
pause
