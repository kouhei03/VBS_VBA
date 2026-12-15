@echo off
chcp 65001 >nul
setlocal
set /p "JSON=入力JSONファイル: "
powershell -NoProfile -Command "$j=Get-Content -LiteralPath '%JSON%' -Raw | ConvertFrom-Json; $j | Export-Csv -LiteralPath '%USERPROFILE%\Desktop\converted.csv' -NoTypeInformation -Encoding UTF8"
