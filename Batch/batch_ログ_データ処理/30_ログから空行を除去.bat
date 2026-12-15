@echo off
chcp 65001 >nul
setlocal
set /p "LOG=入力ログ: "
set "OUT=%USERPROFILE%\Desktop\noblank_log.txt"
powershell -NoProfile -Command "Get-Content -LiteralPath '%LOG%' | Where-Object {$_ -ne ''} | Set-Content -Encoding UTF8 '%OUT%'"
