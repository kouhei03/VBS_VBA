@echo off
chcp 65001 >nul
setlocal
where az >nul 2>&1
if errorlevel 1 echo Azure CLIが必要です。 & exit /b 1
set /p "VAULT=Key Vault名: "
set /p "NAME=シークレット名: "
if "%VAULT%"=="" exit /b 1
echo 秘密情報を画面に表示します。画面共有に注意してください。
set "CONFIRM="
set /p "CONFIRM=表示する場合は SHOW と入力: "
if /i not "%CONFIRM%"=="SHOW" exit /b 0
az keyvault secret show --vault-name "%VAULT%" --name "%NAME%" --query value -o tsv
pause
