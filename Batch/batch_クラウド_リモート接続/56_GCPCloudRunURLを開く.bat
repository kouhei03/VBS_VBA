@echo off
chcp 65001 >nul
setlocal
where gcloud >nul 2>&1
if errorlevel 1 echo Google Cloud CLIが必要です。 & exit /b 1
set /p "PROJECT=GCPプロジェクトID: "
set /p "REGION=リージョン: "
set /p "SERVICE=Cloud Runサービス名: "
if "%SERVICE%"=="" exit /b 1
for /f "usebackq delims=" %%U in (`gcloud run services describe "%SERVICE%" --project "%PROJECT%" --region "%REGION%" --format="value(status.url)"`) do set "URL=%%U"
if "%URL%"=="" echo サービスURLを取得できません。 & exit /b 1
start "" "%URL%"
