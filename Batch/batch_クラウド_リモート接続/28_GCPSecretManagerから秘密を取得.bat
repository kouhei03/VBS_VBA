@echo off
chcp 65001 >nul
setlocal
where gcloud >nul 2>&1
if errorlevel 1 echo Google Cloud CLIが必要です。 & exit /b 1
set /p "PROJECT=GCPプロジェクトID: "
set /p "SECRET=シークレット名: "
if "%SECRET%"=="" exit /b 1
echo 秘密情報を画面に表示します。画面共有に注意してください。
set "CONFIRM="
set /p "CONFIRM=表示する場合は SHOW と入力: "
if /i not "%CONFIRM%"=="SHOW" exit /b 0
gcloud secrets versions access latest --project="%PROJECT%" --secret="%SECRET%"
pause
