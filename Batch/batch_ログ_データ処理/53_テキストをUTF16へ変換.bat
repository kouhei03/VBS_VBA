@echo off
chcp 65001 >nul
setlocal
set /p "FILE=入力テキスト: "
powershell -NoProfile -Command "Get-Content -LiteralPath '%FILE%' -Raw | Set-Content -LiteralPath '%USERPROFILE%\Desktop\utf16_output.txt' -Encoding Unicode"
