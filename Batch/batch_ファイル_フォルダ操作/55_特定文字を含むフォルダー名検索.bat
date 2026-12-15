@echo off
chcp 65001 >nul
setlocal
set /p "DIR=対象フォルダー: "
set /p "TEXT=検索文字列: "
powershell -NoProfile -Command "Get-ChildItem -LiteralPath '%DIR%' -Recurse -Directory -ErrorAction SilentlyContinue | Where-Object Name -like '*%TEXT%*' | Select-Object FullName"
