@echo off
chcp 65001 >nul
setlocal
set /p "DIR=対象フォルダー: "
powershell -NoProfile -Command "Get-ChildItem -LiteralPath '%DIR%' -Recurse -ErrorAction SilentlyContinue | Where-Object FullName -match '\\\\{2,}' | Select-Object FullName"
