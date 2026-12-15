@echo off
chcp 65001 >nul
setlocal
where az >nul 2>&1
if errorlevel 1 echo Azure CLIが必要です。 & exit /b 1
set /p "ACCOUNT=ストレージアカウント名: "
set /p "CONTAINER=コンテナー名: "
set /p "SOURCE=アップロード元ファイルまたはフォルダ: "
set /p "DEST=アップロード先プレフィックス（空欄可）: "
if "%ACCOUNT%"=="" exit /b 1
if exist "%SOURCE%\*" (
  az storage blob upload-batch --account-name "%ACCOUNT%" --destination "%CONTAINER%" --source "%SOURCE%" --destination-path "%DEST%"
) else if exist "%SOURCE%" (
  az storage blob upload --account-name "%ACCOUNT%" --container-name "%CONTAINER%" --name "%DEST%" --file "%SOURCE%"
) else echo アップロード元が見つかりません。 & exit /b 1
pause
