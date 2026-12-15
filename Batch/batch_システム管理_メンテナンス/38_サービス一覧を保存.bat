@echo off
chcp 65001 >nul
setlocal
set "OUT=%USERPROFILE%\Desktop\services.txt"
sc query state= all >"%OUT%"
echo サービス一覧を保存しました: %OUT%
start "" notepad.exe "%OUT%"
