@echo off
chcp 65001 >nul
setlocal
set /p "TASK=タスク名または\フォルダ\タスク名: "
set "CONFIRM="
set /p "CONFIRM=無効化する場合は DISABLE と入力: "
if /i not "%CONFIRM%"=="DISABLE" exit /b 0
schtasks /Change /TN "%TASK%" /DISABLE
