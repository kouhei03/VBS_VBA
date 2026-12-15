@echo off
chcp 65001 >nul
setlocal
set /p "TASK=タスク名または\フォルダ\タスク名: "
schtasks /Change /TN "%TASK%" /ENABLE
