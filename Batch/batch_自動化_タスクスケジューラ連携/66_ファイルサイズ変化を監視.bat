@echo off
chcp 65001 >nul
setlocal
set /p "FILE=監視するファイル: "
set /p "BAT=変化時に実行するBAT: "
powershell -NoProfile -Command "$f='%FILE%';$s=(Get-Item -LiteralPath $f).Length;while((Get-Item -LiteralPath $f).Length-eq$s){Start-Sleep -Seconds 2};Start-Process -FilePath 'cmd.exe' -ArgumentList '/c \"\"%BAT%\"\"'"
