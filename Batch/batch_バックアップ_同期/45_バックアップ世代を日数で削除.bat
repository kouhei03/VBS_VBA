@echo off
chcp 65001 >nul
setlocal
set /p "DIR=バックアップフォルダー: "
set /p "DAYS=保持日数: "
set "CONFIRM="
set /p "CONFIRM=古い世代を削除する場合は DELETE と入力: "
if /i not "%CONFIRM%"=="DELETE" exit /b 0
powershell -NoProfile -Command "$cut=(Get-Date).AddDays(-[int]'%DAYS%'); Get-ChildItem -LiteralPath '%DIR%' -Directory | Where-Object LastWriteTime -lt $cut | Remove-Item -Recurse -Force"
