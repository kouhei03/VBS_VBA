@echo off
chcp 65001 >nul
setlocal
set "OUT=%USERPROFILE%\Desktop\defender_history.txt"
powershell -NoProfile -Command "Get-MpThreatDetection | Format-List" >"%OUT%" 2>&1
echo Defenderスキャン履歴を保存しました: %OUT%
start "" notepad.exe "%OUT%"
