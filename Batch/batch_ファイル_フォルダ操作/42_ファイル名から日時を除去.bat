@echo off
chcp 65001 >nul
setlocal
set /p "DIR=対象フォルダー: "
set /p "PATTERN=パターン（例: *_20????_??????.txt）: "
powershell -NoProfile -Command "Get-ChildItem -LiteralPath '%DIR%' -File | Where-Object Name -match '(_20\d{6}_\d{6})(?=\.[^.]+$)' | Rename-Item -NewName {$_.Name -replace '_20\d{6}_\d{6}',''}"
