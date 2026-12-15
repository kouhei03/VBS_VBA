@echo off
chcp 65001 >nul
setlocal
set /p "DIR=対象フォルダー: "
set /p "DATE=基準日（YYYY-MM-DD）: "
powershell -NoProfile -Command "$cut=[datetime]'%DATE%'; Get-ChildItem -LiteralPath '%DIR%' -Recurse -File -ErrorAction SilentlyContinue | Where-Object LastWriteTime -ge $cut | Format-Table FullName,LastWriteTime -AutoSize"
