@echo off
chcp 65001 >nul
setlocal
echo 1: AWS
echo 2: Azure
echo 3: GCP
echo 4: GitHub
set /p "PROVIDER=クラウドを選択 (1-4): "
if "%PROVIDER%"=="1" start "" "https://console.aws.amazon.com/"
if "%PROVIDER%"=="2" start "" "https://portal.azure.com/"
if "%PROVIDER%"=="3" start "" "https://console.cloud.google.com/"
if "%PROVIDER%"=="4" start "" "https://github.com/login"
