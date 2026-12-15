@echo off
chcp 65001 >nul
setlocal
set "OUT=%USERPROFILE%\Desktop\data_processing_diagnostic.txt"
set /p "DIR=対象フォルダー: "
powershell -NoProfile -Command "$files=Get-ChildItem -LiteralPath '%DIR%' -Recurse -File -ErrorAction SilentlyContinue; [pscustomobject]@{Date=(Get-Date).ToString('s');Files=$files.Count;Bytes=($files|Measure-Object Length -Sum).Sum;Extensions=($files|Group-Object Extension|Sort-Object Count -Descending|Select-Object -First 10|ForEach-Object {$_.Name+':'+$_.Count}) -join ','} | Format-List" >"%OUT%"
start "" notepad.exe "%OUT%"
