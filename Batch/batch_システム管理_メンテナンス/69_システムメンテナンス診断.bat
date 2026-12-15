@echo off
chcp 65001 >nul
setlocal
set "OUT=%USERPROFILE%\Desktop\system_maintenance_diagnostic.txt"
echo システムメンテナンス診断 >"%OUT%"
echo 日時: %DATE% %TIME% >>"%OUT%"
systeminfo >>"%OUT%" 2>&1
wmic logicaldisk get caption,size,freespace >>"%OUT%" 2>&1
sc query type= service state= all >>"%OUT%" 2>&1
echo 診断レポートを保存しました: %OUT%
start "" notepad.exe "%OUT%"
