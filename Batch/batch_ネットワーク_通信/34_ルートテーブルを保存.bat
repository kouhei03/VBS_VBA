@echo off
chcp 65001 >nul
setlocal
set "OUT=%USERPROFILE%\Desktop\routes.txt"
route print >"%OUT%"
echo ルートテーブルを保存しました: %OUT%
start "" notepad.exe "%OUT%"
