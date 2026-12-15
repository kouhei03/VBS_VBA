@echo off
chcp 65001 >nul
setlocal
set /p "DIR=監視フォルダー: "
set /p "BAT=変更時に実行するBAT: "
powershell -NoProfile -Command "$w=New-Object IO.FileSystemWatcher('%DIR%');$w.EnableRaisingEvents=$true;if(Wait-Event -Timeout 300){Start-Process -FilePath 'cmd.exe' -ArgumentList '/c \"\"%BAT%\"\"'}"
