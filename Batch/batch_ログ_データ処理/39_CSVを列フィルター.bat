@echo off
chcp 65001 >nul
setlocal
set /p "CSV=入力CSV: "
set /p "COLUMN=列名: "
set /p "TEXT=一致文字列: "
powershell -NoProfile -Command "Import-Csv -LiteralPath '%CSV%' | Where-Object {$_.'%COLUMN%' -like '*%TEXT%*'} | Export-Csv -LiteralPath '%USERPROFILE%\Desktop\filtered.csv' -NoTypeInformation -Encoding UTF8"
