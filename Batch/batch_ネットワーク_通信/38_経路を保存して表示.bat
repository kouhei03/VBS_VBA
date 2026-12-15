@echo off
chcp 65001 >nul
setlocal
set /p "HOST=ホスト名またはIP: "
set "OUT=%USERPROFILE%\Desktop\tracert_%HOST%.txt"
tracert -d "%HOST%" >"%OUT%"
echo 経路情報を保存しました: %OUT%
start "" notepad.exe "%OUT%"
