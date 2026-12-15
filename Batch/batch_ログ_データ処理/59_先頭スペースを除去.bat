@echo off
chcp 65001 >nul
setlocal
set /p "FILE=入力テキスト: "
powershell -NoProfile -Command "Get-Content -LiteralPath '%FILE%' | ForEach-Object {$_ -replace '^\s+',''} | Set-Content -LiteralPath '%USERPROFILE%\Desktop\trimmed_output.txt' -Encoding UTF8"
