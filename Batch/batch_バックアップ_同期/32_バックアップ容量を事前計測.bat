@echo off
chcp 65001 >nul
setlocal
set /p "SRC=バックアップ元: "
powershell -NoProfile -Command "$s=Get-ChildItem -LiteralPath '%SRC%' -Recurse -File -ErrorAction SilentlyContinue | Measure-Object Length -Sum; [pscustomobject]@{Files=$s.Count;Bytes=$s.Sum;MiB=[Math]::Round($s.Sum/1MB,2)} | Format-List"
