@echo off
chcp 65001 >nul
setlocal
set /p "DIR=対象フォルダー: "
set /p "DAYS=以内の日数: "
powershell -NoProfile -Command "$cut=(Get-Date).AddDays(-[int]'%DAYS%'); Get-ChildItem -LiteralPath '%DIR%' -Recurse -File -ErrorAction SilentlyContinue | Where-Object LastWriteTime -ge $cut | Sort-Object LastWriteTime -Descending | Format-Table FullName,Length,LastWriteTime -AutoSize"
