@echo off
chcp 65001 >nul
setlocal
set /p "FILE=監視するファイル: "
set /p "BAT=更新時に実行するBAT: "
powershell -NoProfile -Command "$f='%FILE%';$t=(Get-Item -LiteralPath $f).LastWriteTimeUtc;Start-Sleep -Seconds 2;while((Get-Item -LiteralPath $f).LastWriteTimeUtc -eq $t){Start-Sleep -Seconds 2};Start-Process -FilePath 'cmd.exe' -ArgumentList '/c \"\"%BAT%\"\"'"
