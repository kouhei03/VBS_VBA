@echo off
chcp 65001 >nul
setlocal
set /p "PROCESS=監視するプロセス名（.exe なし）: "
set /p "APP=再起動するアプリの exe パス: "
set /p "DELAY=停止検知後の待機秒数: "
if "%PROCESS%"=="" exit /b 1
if not exist "%APP%" echo アプリが見つかりません。 & exit /b 1
echo Ctrl+Cで監視を停止します。
:loop
tasklist /FI "IMAGENAME eq %PROCESS%.exe" 2>nul | find /i "%PROCESS%.exe" >nul
if errorlevel 1 (
  echo プロセスが停止しました。再起動します。
  timeout /t %DELAY% /nobreak >nul
  start "" "%APP%"
)
timeout /t 5 /nobreak >nul
goto loop
