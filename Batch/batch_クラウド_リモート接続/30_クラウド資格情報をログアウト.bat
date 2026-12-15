@echo off
chcp 65001 >nul
setlocal
echo 1: AWS
echo 2: Azure
echo 3: GCP
set /p "PROVIDER=クラウドを選択 (1-3): "
set "CONFIRM="
set /p "CONFIRM=資格情報セッションを終了する場合は LOGOUT と入力: "
if /i not "%CONFIRM%"=="LOGOUT" exit /b 0
if "%PROVIDER%"=="1" aws sso logout
if "%PROVIDER%"=="2" az logout
if "%PROVIDER%"=="3" gcloud auth revoke --all
pause
