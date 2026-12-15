@echo off
chcp 65001 >nul
setlocal
set "OUT=%USERPROFILE%\Desktop\session_users.txt"
query user >"%OUT%" 2>&1
echo セッションユーザー一覧を保存しました: %OUT%
start "" notepad.exe "%OUT%"
