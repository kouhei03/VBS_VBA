@echo off
chcp 65001 >nul
setlocal
set /p "LOG=入力ログ: "
powershell -NoProfile -Command "Get-Content -LiteralPath '%LOG%' | Select-String -Pattern 'https?://[^\s]+' -AllMatches | ForEach-Object {$_.Matches.Value} | Sort-Object -Unique"
