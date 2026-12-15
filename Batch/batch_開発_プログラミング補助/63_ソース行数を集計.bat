@echo off
chcp 65001 >nul
setlocal
set /p "DIR=ソースフォルダー: "
powershell -NoProfile -Command "Get-ChildItem -LiteralPath '%DIR%' -Recurse -File -Include *.cs,*.java,*.js,*.ts,*.py,*.vb,*.cbl | ForEach-Object {[pscustomobject]@{File=$_.FullName;Lines=(Get-Content $_.FullName -ErrorAction SilentlyContinue).Count}} | Measure-Object Lines -Sum"
