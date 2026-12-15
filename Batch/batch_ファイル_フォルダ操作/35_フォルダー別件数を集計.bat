@echo off
chcp 65001 >nul
setlocal
set /p "DIR=対象フォルダー: "
powershell -NoProfile -Command "Get-ChildItem -LiteralPath '%DIR%' -Directory -ErrorAction SilentlyContinue | ForEach-Object {[pscustomobject]@{Folder=$_.FullName;Count=(Get-ChildItem $_.FullName -File -Recurse -ErrorAction SilentlyContinue).Count}} | Format-Table -AutoSize"
