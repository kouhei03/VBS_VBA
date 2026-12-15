@echo off
chcp 65001 >nul
setlocal
set /p "HOST=接診先ホスト名またはIP: "
set "OUT=%USERPROFILE%\Desktop\remote_connection_diagnostic.txt"
echo リモート接続診断 >"%OUT%"
echo 日時: %DATE% %TIME% >>"%OUT%"
echo 対象: %HOST% >>"%OUT%"
ipconfig /all >>"%OUT%" 2>&1
route print >>"%OUT%" 2>&1
nslookup "%HOST%" >>"%OUT%" 2>&1
tracert -d -h 15 "%HOST%" >>"%OUT%" 2>&1
echo レポートを保存しました: %OUT%
start "" notepad.exe "%OUT%"
