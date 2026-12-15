@echo off
chcp 65001 >nul
setlocal
set /p "DIR=対象フォルダー: "
set /p "DAYS=経過日数: "
powershell -NoProfile -Command "$cut=(Get-Date).AddDays(-[int]'%DAYS%'); Get-ChildItem -LiteralPath '%DIR%' -Recurse -File -ErrorAction SilentlyContinue | Where-Object LastWriteTime -lt $cut | Sort-Object LastWriteTime | Format-Table FullName,Length,LastWriteTime -AutoSize"
