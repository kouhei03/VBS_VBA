@echo off
chcp 65001 >nul
setlocal
set "OUT=%USERPROFILE%\Desktop\drive_info.txt"
fsutil fsinfo drives >"%OUT%"
fsutil fsinfo statistics C: >>"%OUT%" 2>&1
echo ドライブ情報を保存しました: %OUT%
start "" notepad.exe "%OUT%"
