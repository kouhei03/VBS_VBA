@echo off
chcp 65001 >nul
setlocal
set "OUT=%USERPROFILE%\Desktop\suspicious_processes.txt"
powershell -NoProfile -Command "Get-CimInstance Win32_Process | Select-Object ProcessId,Name,ExecutablePath,CommandLine,ParentProcessId | Sort-Object Name | Format-Table -Wrap" >"%OUT%"
echo プロセス一覧を保存しました。脅威判定は実行しません: %OUT%
start "" notepad.exe "%OUT%"
