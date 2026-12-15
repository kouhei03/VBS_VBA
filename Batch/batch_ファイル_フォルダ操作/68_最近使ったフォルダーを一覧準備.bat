@echo off
chcp 65001 >nul
setlocal
set "OUT=%USERPROFILE%\Desktop\recent_folders.txt"
powershell -NoProfile -Command "Get-ChildItem -LiteralPath $env:USERPROFILE -Directory -Recurse -ErrorAction SilentlyContinue | Sort-Object LastWriteTime -Descending | Select-Object -First 100 FullName,LastWriteTime | Format-Table -AutoSize" >"%OUT%"
