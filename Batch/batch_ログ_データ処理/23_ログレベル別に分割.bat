@echo off
chcp 65001 >nul
setlocal
set /p "LOG=入力ログ: "
set /p "OUT=出力フォルダー: "
powershell -NoProfile -Command "Get-Content -LiteralPath '%LOG%' | ForEach-Object {switch -Regex ($_){'ERROR|FAIL|失敗'{$level='error'}'WARN|警告'{$level='warn'}default{$level='info'}}; Add-Content -LiteralPath (Join-Path '%OUT%' ($level+'.txt')) -Value $_}"
