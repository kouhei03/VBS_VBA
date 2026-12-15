@echo off
chcp 65001 >nul
setlocal
set /p "DIR=ログフォルダー: "
powershell -NoProfile -Command "Get-ChildItem -LiteralPath '%DIR%' -File | Group-Object {$_.LastWriteTime.ToString('yyyy-MM-dd')} | Sort-Object Name | Select-Object Name,Count"
