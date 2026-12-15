@echo off
chcp 65001 >nul
setlocal
set /p "CSV=入力CSV: "
powershell -NoProfile -Command "$lines=Get-Content -LiteralPath '%CSV%'; $counts=$lines | ForEach-Object {$_.Split(',').Count} | Group-Object; $counts | Format-Table Name,Count"
