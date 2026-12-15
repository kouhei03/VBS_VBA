@echo off
chcp 65001 >nul
setlocal
where aws >nul 2>&1
if errorlevel 1 echo AWS CLIが必要です。 & exit /b 1
set /p "SECRET=シークレット名またはARN: "
set /p "REGION=リージョン: "
if "%SECRET%"=="" exit /b 1
echo 秘密情報を画面に表示します。画面共有に注意してください。
set "CONFIRM="
set /p "CONFIRM=表示する場合は SHOW と入力: "
if /i not "%CONFIRM%"=="SHOW" exit /b 0
aws secretsmanager get-secret-value --secret-id "%SECRET%" --region "%REGION%"
pause
