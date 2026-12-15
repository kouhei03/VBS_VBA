@echo off
chcp 65001 >nul
setlocal
set /p "DIR=対象フォルダー: "
set /p "PATTERN=対象パターン（例: *.jpg）: "
powershell -NoProfile -Command "$i=1; Get-ChildItem -LiteralPath '%DIR%' -Filter '%PATTERN%' -File | Sort-Object Name | ForEach-Object {Rename-Item $_.FullName ('{0:D4}{1}' -f $i,$_.Extension); $i++}"
