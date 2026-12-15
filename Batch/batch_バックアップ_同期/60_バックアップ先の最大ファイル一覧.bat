@echo off
chcp 65001 >nul
setlocal
set /p "DIR=バックアップフォルダー: "
powershell -NoProfile -Command "Get-ChildItem -LiteralPath '%DIR%' -Recurse -File -ErrorAction SilentlyContinue | Sort-Object Length -Descending | Select-Object -First 20 FullName,Length,LastWriteTime | Format-Table -AutoSize"
