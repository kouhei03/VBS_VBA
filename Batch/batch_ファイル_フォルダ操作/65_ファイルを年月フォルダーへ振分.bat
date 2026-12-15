@echo off
chcp 65001 >nul
setlocal
set /p "DIR=対象フォルダー: "
powershell -NoProfile -Command "Get-ChildItem -LiteralPath '%DIR%' -File | ForEach-Object {$d=$_.LastWriteTime.ToString('yyyyMM');$dst=Join-Path '%DIR%' $d;if(-not(Test-Path $dst)){New-Item -ItemType Directory -Path $dst|Out-Null};Move-Item $_.FullName -Destination $dst}"
