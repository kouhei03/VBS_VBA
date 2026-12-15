@echo off
chcp 65001 >nul
setlocal
set "OUT=%USERPROFILE%\Desktop\system_info.txt"
systeminfo >"%OUT%"
echo システム情報を保存しました: %OUT%
start "" notepad.exe "%OUT%"
