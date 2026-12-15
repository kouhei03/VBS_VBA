@echo off
chcp 65001 >nul
setlocal
set /p "FILE=入力テキスト: "
powershell -NoProfile -Command "$text=Get-Content -LiteralPath '%FILE%' -Raw -Encoding UTF8; [IO.File]::WriteAllText('%USERPROFILE%\Desktop\sjis_output.txt',$text,[Text.Encoding]::GetEncoding(932))"
