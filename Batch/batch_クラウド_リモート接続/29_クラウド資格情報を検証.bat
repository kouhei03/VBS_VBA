@echo off
chcp 65001 >nul
setlocal
echo 1: AWS
echo 2: Azure
echo 3: GCP
set /p "PROVIDER=クラウドを選択 (1-3): "
if "%PROVIDER%"=="1" aws sts get-caller-identity
if "%PROVIDER%"=="2" az account show
if "%PROVIDER%"=="3" gcloud auth list
pause
