@echo off
chcp 65001 >nul
setlocal
set /p "DIR=対象フォルダー: "
set "OUT=%USERPROFILE%\Desktop\zero_byte_files.txt"
powershell -NoProfile -Command "Get-ChildItem -LiteralPath '%DIR%' -Recurse -File -ErrorAction SilentlyContinue | Where-Object Length -eq 0 | Select-Object FullName | Format-Table -HideTableHeaders" >"%OUT%"
