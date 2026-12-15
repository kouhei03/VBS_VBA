@echo off
chcp 65001 >nul
setlocal
set "OUT=%USERPROFILE%\Desktop\network_adapters.txt"
ipconfig /all >"%OUT%"
powershell -NoProfile -Command "Get-NetAdapter | Format-Table -AutoSize" >>"%OUT%"
echo ネットワーク情報を保存しました: %OUT%
start "" notepad.exe "%OUT%"
