@echo off
chcp 65001 >nul
setlocal
set /p "DIR=対象フォルダー: "
powershell -NoProfile -Command "Get-ChildItem -LiteralPath '%DIR%' -File | ForEach-Object {$e=if($_.Extension){$_.Extension.TrimStart('.')}else{'none'};$dst=Join-Path '%DIR%' $e;if(-not(Test-Path $dst)){New-Item -ItemType Directory -Path $dst|Out-Null};Move-Item $_.FullName -Destination $dst}"
