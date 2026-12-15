@echo off
chcp 65001 >nul
setlocal
set /p "DIR=対象フォルダー: "
powershell -NoProfile -Command "$dir='%DIR%'; Get-ChildItem -LiteralPath $dir -File | ForEach-Object {$ext=if($_.Extension){$_.Extension.TrimStart('.')}else{'no_extension'};$dst=Join-Path $dir $ext;if(-not(Test-Path $dst)){New-Item -ItemType Directory -Path $dst|Out-Null};Move-Item $_.FullName -Destination $dst}"
