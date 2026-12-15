@echo off
chcp 65001 >nul
setlocal
set /p "CSV=入力CSV: "
set /p "COLUMN=数値列名: "
powershell -NoProfile -Command "Import-Csv -LiteralPath '%CSV%' | Measure-Object -Property '%COLUMN%' -Sum -Average -Maximum -Minimum"
