@echo off
chcp 65001 >nul
setlocal
set /p "APP=起動するアプリの exe パス: "
set /p "PROCESS=待機するプロセス名（.exe なし）: "
set /p "TIMEOUT=最大待機秒数: "
if "%APP%"=="" exit /b 1
if not exist "%APP%" echo アプリが見つかりません。 & exit /b 1
if "%PROCESS%"=="" exit /b 1
set /a WAIT_MAX=%TIMEOUT% 2>nul
if %WAIT_MAX% LSS 1 set /a WAIT_MAX=60
for /l %%I in (1,1,%WAIT_MAX%) do (
  tasklist /FI "IMAGENAME eq %PROCESS%.exe" 2>nul | find /i "%PROCESS%.exe" >nul
  if not errorlevel 1 (
    start "" "%APP%"
    echo 起動しました。
    pause
    exit /b 0
  )
  timeout /t 1 /nobreak >nul
)
echo 待機プロセスが開始しませんでした。 & exit /b 1
