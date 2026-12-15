@echo off
chcp 65001 >nul
setlocal
set /p "FILE=入力テキスト: "
powershell -NoProfile -Command "(Get-Content -LiteralPath '%FILE%' -Raw).Replace(\"`t\",'    ') | Set-Content -LiteralPath '%USERPROFILE%\Desktop\spaces_output.txt' -Encoding UTF8"
