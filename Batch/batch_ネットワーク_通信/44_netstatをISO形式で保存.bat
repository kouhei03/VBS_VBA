@echo off
chcp 65001 >nul
setlocal
set "OUT=%USERPROFILE%\Desktop\netstat.txt"
netstat -ano >"%OUT%"
echo netstat一覧を保存しました: %OUT%
start "" notepad.exe "%OUT%"
