@echo off
chcp 65001 >nul
setlocal
set /p "DIR=対象フォルダー: "
powershell -NoProfile -Command "Get-ChildItem -LiteralPath '%DIR%' -Recurse -File | Sort-Object Length -Descending | Select-Object FullName,Length,LastWriteTime | Format-Table -AutoSize"
