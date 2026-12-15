@echo off
chcp 65001 >nul
setlocal
set /p "CONFLICT=競合プロセス名（.exe なし）: "
set /p "APP=起動するアプリの exe パス: "
if "%CONFLICT%"=="" exit /b 1
tasklist /FI "IMAGENAME eq %CONFLICT%.exe" 2>nul | find /i "%CONFLICT%.exe" >nul
if not errorlevel 1 (
  echo 競合プロセスが起動中です。
  exit /b 1
)
if exist "%APP%" start "" "%APP%" else echo アプリが見つかりません。
pause
