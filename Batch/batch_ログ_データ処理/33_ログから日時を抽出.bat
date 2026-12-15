@echo off
chcp 65001 >nul
setlocal
set /p "LOG=入力ログ: "
powershell -NoProfile -Command "Get-Content -LiteralPath '%LOG%' | Select-String -Pattern '\d{4}-\d{2}-\d{2}( \d{2}:\d{2}:\d{2})?' | ForEach-Object Line"
