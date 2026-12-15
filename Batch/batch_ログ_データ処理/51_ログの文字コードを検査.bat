@echo off
chcp 65001 >nul
setlocal
set /p "FILE=対象ファイル: "
powershell -NoProfile -Command "$b=[IO.File]::ReadAllBytes('%FILE%'); [pscustomobject]@{BOM=$b[0..([Math]::Min(3,$b.Length-1))] -join ',';UTF8=[Text.Encoding]::UTF8.GetString($b)} | Format-List"
