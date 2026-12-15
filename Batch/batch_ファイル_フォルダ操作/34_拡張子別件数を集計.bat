@echo off
chcp 65001 >nul
setlocal
set /p "DIR=対象フォルダー: "
powershell -NoProfile -Command "Get-ChildItem -LiteralPath '%DIR%' -Recurse -File -ErrorAction SilentlyContinue | Group-Object Extension | Sort-Object Count -Descending | Select-Object Name,Count | Format-Table -AutoSize"
