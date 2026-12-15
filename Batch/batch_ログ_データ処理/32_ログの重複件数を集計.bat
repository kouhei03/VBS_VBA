@echo off
chcp 65001 >nul
setlocal
set /p "LOG=入力ログ: "
powershell -NoProfile -Command "Get-Content -LiteralPath '%LOG%' | Group-Object | Sort-Object Count -Descending | Select-Object Count,Name | Format-Table -AutoSize"
