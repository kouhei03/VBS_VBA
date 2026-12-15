@echo off
chcp 65001 >nul
setlocal
set /p "PROJECT=GCPプロジェクトID（任意）: "
if "%PROJECT%"=="" (
  start "" "https://console.cloud.google.com/cloudshell"
) else (
  start "" "https://console.cloud.google.com/cloudshell?project=%PROJECT%"
)
