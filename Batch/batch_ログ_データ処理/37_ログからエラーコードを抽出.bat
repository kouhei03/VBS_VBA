@echo off
chcp 65001 >nul
setlocal
set /p "LOG=入力ログ: "
powershell -NoProfile -Command "Get-Content -LiteralPath '%LOG%' | Select-String -Pattern '(?:error|err|code)[ =:]?[A-Z0-9-]*\d+' -AllMatches | ForEach-Object Line"
