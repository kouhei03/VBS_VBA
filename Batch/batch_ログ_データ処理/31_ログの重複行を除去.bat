@echo off
chcp 65001 >nul
setlocal
set /p "LOG=入力ログ: "
set "OUT=%USERPROFILE%\Desktop\unique_log.txt"
powershell -NoProfile -Command "Get-Content -LiteralPath '%LOG%' | Sort-Object -Unique | Set-Content -Encoding UTF8 '%OUT%'"
