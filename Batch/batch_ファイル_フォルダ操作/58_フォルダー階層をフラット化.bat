@echo off
chcp 65001 >nul
setlocal
set /p "DIR=対象フォルダー: "
set "CONFIRM="
set /p "CONFIRM=フラット化する場合は FLATTEN と入力: "
if /i not "%CONFIRM%"=="FLATTEN" exit /b 0
powershell -NoProfile -Command "Get-ChildItem -LiteralPath '%DIR%' -Recurse -File | ForEach-Object {Move-Item $_.FullName -Destination (Join-Path '%DIR%' $_.Name) -ErrorAction SilentlyContinue}"
