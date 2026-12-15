@echo off
chcp 65001 >nul
setlocal
set /p "DIR=確認フォルダー: "
powershell -NoProfile -Command "Get-ChildItem -LiteralPath '%DIR%' -Recurse -File -ErrorAction SilentlyContinue | ForEach-Object {try{$s=[IO.File]::Open($_.FullName,'Open','Read','ReadWrite');$s.Close()}catch{$_}}"
