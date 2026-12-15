@echo off
chcp 65001 >nul
setlocal
set /p "TASK=タスク名または\フォルダ\タスク名: "
set "CONFIRM="
set /p "CONFIRM=終了する場合は END と入力: "
if /i not "%CONFIRM%"=="END" exit /b 0
schtasks /End /TN "%TASK%"
