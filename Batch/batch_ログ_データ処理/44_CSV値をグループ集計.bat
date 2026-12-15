@echo off
chcp 65001 >nul
setlocal
set /p "CSV=入力CSV: "
set /p "COLUMN=グループ列名: "
powershell -NoProfile -Command "Import-Csv -LiteralPath '%CSV%' | Group-Object '%COLUMN%' | Select-Object Count,Name | Format-Table -AutoSize"
