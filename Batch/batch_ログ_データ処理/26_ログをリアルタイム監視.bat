@echo off
chcp 65001 >nul
setlocal
set /p "LOG=監視ログ: "
powershell -NoProfile -Command "Get-Content -LiteralPath '%LOG%' -Wait -Tail 20"
