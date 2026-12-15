@echo off
chcp 65001 >nul
setlocal
set /p "DIR=対象フォルダー: "
powershell -NoProfile -Command "Get-ChildItem -LiteralPath '%DIR%' -Recurse -File | Select-Object @{n='Length';e={$_.Name.Length}},FullName | Sort-Object Length -Descending | Format-Table -AutoSize"
