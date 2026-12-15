@echo off
chcp 65001 >nul
setlocal
set "OUT=%USERPROFILE%\Desktop\threat_detection.txt"
powershell -NoProfile -Command "Get-MpThreatDetection | Format-List" >"%OUT%" 2>&1
echo 脅威検出一覧を保存しました: %OUT%
start "" notepad.exe "%OUT%"
