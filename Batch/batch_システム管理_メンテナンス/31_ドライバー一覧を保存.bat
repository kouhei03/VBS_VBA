@echo off
chcp 65001 >nul
setlocal
set "OUT=%USERPROFILE%\Desktop\drivers.txt"
driverquery /v /fo list >"%OUT%"
echo ドライバー一覧を保存しました: %OUT%
start "" notepad.exe "%OUT%"
