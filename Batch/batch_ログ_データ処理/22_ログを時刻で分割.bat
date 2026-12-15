@echo off
chcp 65001 >nul
setlocal
set /p "LOG=入力ログ: "
set /p "OUT=出力フォルダー: "
powershell -NoProfile -Command "Get-Content -LiteralPath '%LOG%' | Group-Object {[regex]::Match($_,'\d{2}:\d{2}').Value} | ForEach-Object {if($_.Name){Set-Content -LiteralPath (Join-Path '%OUT%' ($_.Name.Replace(':','')+'.txt')) -Value $_.Group}}"
