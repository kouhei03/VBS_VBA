@echo off
chcp 65001 >nul
setlocal
set "OUT=%USERPROFILE%\Desktop\network_connections.txt"
netstat -ano >"%OUT%"
powershell -NoProfile -Command "Get-NetTCPConnection -State Established | Format-Table -AutoSize" >>"%OUT%"
echo ネットワーク接続一覧を保存しました: %OUT%
start "" notepad.exe "%OUT%"
