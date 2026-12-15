@echo off
chcp 65001 >nul
setlocal
set /p "CSV=入力CSV: "
powershell -NoProfile -Command "(Get-Content -LiteralPath '%CSV%' -First 1).Split(',')"
