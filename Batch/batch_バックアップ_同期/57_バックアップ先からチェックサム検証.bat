@echo off
chcp 65001 >nul
setlocal
set /p "DIR=バックアップフォルダー: "
set "OUT=%USERPROFILE%\Desktop\backup_hash_validation.txt"
powershell -NoProfile -Command "Get-ChildItem -LiteralPath '%DIR%' -Recurse -File -ErrorAction SilentlyContinue | Get-FileHash -Algorithm SHA256 | Format-Table -AutoSize" >"%OUT%"
start "" notepad.exe "%OUT%"
