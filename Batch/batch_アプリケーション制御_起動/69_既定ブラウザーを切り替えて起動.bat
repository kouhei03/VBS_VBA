@echo off
chcp 65001 >nul
setlocal
set /p "URL=開くURL: "
set /p "BROWSER=ブラウザーexeパス（空欄で既定ブラウザー）: "
if "%URL%"=="" exit /b 1
if "%BROWSER%"=="" (
  start "" "%URL%"
) else (
  if exist "%BROWSER%" start "" "%BROWSER%" "%URL%" else echo ブラウザーが見つかりません。
)
pause
