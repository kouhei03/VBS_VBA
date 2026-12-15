@echo off
chcp 65001 >nul
setlocal
set /p "DIR=ログフォルダー: "
for /f "delims=" %%F in ('dir /b /o-d /a-d "%DIR%\*.log" 2^>nul') do (
  start "" notepad.exe "%DIR%\%%F"
  exit /b 0
)
echo ログが見つかりません。
