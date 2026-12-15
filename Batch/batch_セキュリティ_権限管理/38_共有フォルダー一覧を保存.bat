@echo off
chcp 65001 >nul
setlocal
set "OUT=%USERPROFILE%\Desktop\shares.txt"
net share >"%OUT%"
echo 共有一覧を保存しました: %OUT%
start "" notepad.exe "%OUT%"
