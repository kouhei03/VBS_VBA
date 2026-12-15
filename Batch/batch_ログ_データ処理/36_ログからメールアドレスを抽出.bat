@echo off
chcp 65001 >nul
setlocal
set /p "LOG=入力ログ: "
powershell -NoProfile -Command "Get-Content -LiteralPath '%LOG%' | Select-String -Pattern '[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}' -AllMatches | ForEach-Object {$_.Matches.Value} | Sort-Object -Unique"
