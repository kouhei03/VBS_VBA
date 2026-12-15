@echo off
chcp 65001 >nul
setlocal
set /p "DIR=バックアップフォルダー: "
set "OUT=%USERPROFILE%\Desktop\backup_sha256.txt"
powershell -NoProfile -Command "Get-ChildItem -LiteralPath '%DIR%' -Recurse -File | ForEach-Object {[pscustomobject]@{File=$_.FullName;SHA256=(Get-FileHash $_.FullName -Algorithm SHA256).Hash}} | Export-Csv -NoTypeInformation -Encoding UTF8 '%OUT%.csv'; Get-ChildItem -LiteralPath '%DIR%' -Recurse -File | Get-FileHash -Algorithm SHA256 >'%OUT%'"
pause
