@echo off
chcp 65001 >nul
setlocal
set /p "DIR=対象フォルダー: "
powershell -NoProfile -Command "Get-ChildItem -LiteralPath '%DIR%' -Recurse -File | ForEach-Object {Rename-Item $_.FullName -NewName $_.Name.ToLowerInvariant() -ErrorAction SilentlyContinue}"
