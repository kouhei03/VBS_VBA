@echo off
chcp 65001 >nul
setlocal
set /p "DRIVE=監視するドライブ（例: D:）: "
set /p "APP=起動するアプリの exe パス: "
if "%DRIVE%"=="" exit /b 1
if not exist "%APP%" echo アプリが見つかりません。 & exit /b 1
:wait
if exist "%DRIVE%\*" (
  start "" "%APP%"
  echo ドライブ接続を検知して起動しました。
  pause
  exit /b 0
)
timeout /t 5 /nobreak >nul
goto wait
