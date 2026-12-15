@echo off
chcp 65001 >nul
setlocal
set "OUT=%USERPROFILE%\Desktop\local_groups.txt"
net localgroup >"%OUT%"
echo グループ一覧を保存しました: %OUT%
start "" notepad.exe "%OUT%"
