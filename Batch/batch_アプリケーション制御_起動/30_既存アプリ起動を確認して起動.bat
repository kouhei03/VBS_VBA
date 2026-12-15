@echo off
chcp 65001 >nul
setlocal
set /p "PROCESS=プロセス名（.exe なし）: "
set /p "APP=起動するアプリの exe パス: "
if "%PROCESS%"=="" exit /b 1
tasklist /FI "IMAGENAME eq %PROCESS%.exe" 2>nul | find /i "%PROCESS%.exe" >nul
if not errorlevel 1 (
  echo すでに起動しています。
  pause
  exit /b 0
)
if exist "%APP%" start "" "%APP%" else echo アプリが見つかりません。
pause
