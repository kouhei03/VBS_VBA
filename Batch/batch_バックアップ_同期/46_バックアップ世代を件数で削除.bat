@echo off
chcp 65001 >nul
setlocal
set /p "DIR=バックアップフォルダー: "
set /p "KEEP=残す世代数: "
powershell -NoProfile -Command "$keep=[int]'%KEEP%'; $items=Get-ChildItem -LiteralPath '%DIR%' -Directory | Sort-Object LastWriteTime -Descending; if($items.Count -gt $keep){$items[$keep..($items.Count-1)] | Remove-Item -Recurse -Force -WhatIf}"
