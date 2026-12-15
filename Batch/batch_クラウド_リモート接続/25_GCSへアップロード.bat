@echo off
chcp 65001 >nul
setlocal
where gsutil >nul 2>&1
if errorlevel 1 echo gsutilが必要です。 & exit /b 1
set /p "SOURCE=アップロード元ファイルまたはフォルダ: "
set /p "DEST=gs://バケット/プレフィックス: "
if "%SOURCE%"=="" exit /b 1
if "%DEST%"=="" exit /b 1
if exist "%SOURCE%\*" gsutil -m cp -r "%SOURCE%\*" "%DEST%"
if exist "%SOURCE%" if not exist "%SOURCE%\*" gsutil cp "%SOURCE%" "%DEST%"
if not exist "%SOURCE%" echo アップロード元が見つかりません。 & exit /b 1
