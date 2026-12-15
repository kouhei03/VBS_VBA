@echo off
chcp 65001 >nul
setlocal
set /p "LOG=入力ログ: "
set "OUT=%USERPROFILE%\Desktop\sorted_log.txt"
powershell -NoProfile -Command "Get-Content -LiteralPath '%LOG%' | Sort-Object | Set-Content -Encoding UTF8 '%OUT%'"
