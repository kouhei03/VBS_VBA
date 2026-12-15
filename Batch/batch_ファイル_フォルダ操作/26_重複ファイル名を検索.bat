@echo off
chcp 65001 >nul
setlocal
set /p "DIR=対象フォルダー: "
powershell -NoProfile -Command "Get-ChildItem -LiteralPath '%DIR%' -Recurse -File | Group-Object Name | Where-Object Count -gt 1 | Select-Object Name,Count,Group | Format-List"
