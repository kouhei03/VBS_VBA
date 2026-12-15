@echo off
chcp 65001 >nul
setlocal
set "OUT=%USERPROFILE%\Desktop\ipconfig.txt"
ipconfig /all >"%OUT%"
echo IP設定を保存しました: %OUT%
start "" notepad.exe "%OUT%"
