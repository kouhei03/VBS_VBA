@echo off
chcp 65001 >nul
setlocal
set /p "CSV=入力CSV: "
set /p "COLUMN=並べ替え列名: "
set "OUT=%USERPROFILE%\Desktop\sorted.csv"
powershell -NoProfile -Command "Import-Csv -LiteralPath '%CSV%' | Sort-Object '%COLUMN%' | Export-Csv -LiteralPath '%OUT%' -NoTypeInformation -Encoding UTF8"
