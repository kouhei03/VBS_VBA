@echo off
chcp 65001 >nul
setlocal
set /p "TASK=タスク名または\フォルダ\タスク名: "
set "OUT=%USERPROFILE%\Desktop\task_history.txt"
schtasks /Query /TN "%TASK%" /V /FO LIST >"%OUT%"
start "" notepad.exe "%OUT%"
