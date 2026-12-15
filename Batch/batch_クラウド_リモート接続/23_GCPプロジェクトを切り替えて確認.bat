@echo off
chcp 65001 >nul
setlocal
where gcloud >nul 2>&1
if errorlevel 1 echo Google Cloud CLIが必要です。 & exit /b 1
set /p "PROJECT=GCPプロジェクトID: "
if "%PROJECT%"=="" exit /b 1
gcloud auth login
gcloud config set project "%PROJECT%"
gcloud projects describe "%PROJECT%"
pause
