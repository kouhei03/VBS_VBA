@echo off
chcp 65001 >nul
setlocal
set /p "CSV=入力CSV: "
powershell -NoProfile -Command "Import-Csv -LiteralPath '%CSV%' | Sort-Object -Unique | Export-Csv -LiteralPath '%USERPROFILE%\Desktop\unique.csv' -NoTypeInformation -Encoding UTF8"
