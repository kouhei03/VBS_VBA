@echo off
chcp 65001 >nul
setlocal
set /p "PROCESS=終了を待つプロセス名（.exe なし）: "
set /p "APP=終了後に起動するアプリの exe パス: "
if "%PROCESS%"=="" exit /b 1
if "%APP%"=="" exit /b 1
echo 対象プロセスの終了を待機します。
:wait
tasklist /FI "IMAGENAME eq %PROCESS%.exe" 2>nul | find /i "%PROCESS%.exe" >nul
if errorlevel 1 goto launch
timeout /t 2 /nobreak >nul
goto wait
:launch
if exist "%APP%" (
  start "" "%APP%"
  echo 次のアプリを起動しました。
) else echo アプリが見つかりません。
pause
