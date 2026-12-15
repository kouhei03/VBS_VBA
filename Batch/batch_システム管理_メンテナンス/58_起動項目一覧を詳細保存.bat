@echo off
chcp 65001 >nul
setlocal
set "OUT=%USERPROFILE%\Desktop\startup_items.txt"
powershell -NoProfile -Command "Get-CimInstance Win32_StartupCommand | Select-Object Name,Command,Location,User | Format-Table -Wrap -AutoSize" >"%OUT%"
echo 起動項目を保存しました: %OUT%
start "" notepad.exe "%OUT%"
