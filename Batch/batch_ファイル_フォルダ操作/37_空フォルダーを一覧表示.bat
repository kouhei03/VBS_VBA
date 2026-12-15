@echo off
chcp 65001 >nul
setlocal
set /p "DIR=対象フォルダー: "
powershell -NoProfile -Command "Get-ChildItem -LiteralPath '%DIR%' -Recurse -Directory -ErrorAction SilentlyContinue | Where-Object {(Get-ChildItem $_.FullName -Force -ErrorAction SilentlyContinue).Count -eq 0} | Select-Object FullName"
