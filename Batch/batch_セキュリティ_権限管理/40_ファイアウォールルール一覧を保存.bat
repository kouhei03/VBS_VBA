@echo off
chcp 65001 >nul
setlocal
set "OUT=%USERPROFILE%\Desktop\firewall_rules.txt"
netsh advfirewall firewall show rule name=all >"%OUT%"
echo ファイアウォールルール一覧を保存しました: %OUT%
start "" notepad.exe "%OUT%"
