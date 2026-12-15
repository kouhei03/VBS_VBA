@echo off
chcp 65001 >nul
setlocal
set /p "JSON=入力JSONファイル: "
powershell -NoProfile -Command "try{Get-Content -LiteralPath '%JSON%' -Raw | ConvertFrom-Json -ErrorAction Stop; Write-Host 'JSONは有効です。'}catch{Write-Error $_}"
