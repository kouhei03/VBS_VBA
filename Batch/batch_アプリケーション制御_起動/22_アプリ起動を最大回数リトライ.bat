@echo off
chcp 65001 >nul
setlocal
set /p "APP=起動するアプリの exe パス: "
set /p "RETRIES=リトライ回数（例: 3）: "
if "%APP%"=="" exit /b 1
if not exist "%APP%" echo アプリが見つかりません。 & exit /b 1
set /a COUNT=%RETRIES% 2>nul
if %COUNT% LSS 1 set /a COUNT=1
for /l %%I in (1,1,%COUNT%) do (
  start "" "%APP%"
  if not errorlevel 1 echo 起動要求 %%I 回目: 成功 & pause & exit /b 0
  echo 起動要求 %%I 回目: 失敗
  timeout /t 2 /nobreak >nul
)
echo リトライ上限に達しました。 & exit /b 1
