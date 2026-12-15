@echo off
chcp 65001 >nul
setlocal
set "OUT=%USERPROFILE%\Desktop\failed_logons.txt"
powershell -NoProfile -Command "Get-WinEvent -FilterHashtable @{LogName='Security';Id=4625} -MaxEvents 500 | Format-Table TimeCreated,Id,Message -Wrap" >"%OUT%"
echo 失敗ログオン履歴を保存しました: %OUT%
start "" notepad.exe "%OUT%"
