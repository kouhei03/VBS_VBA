@echo off
chcp 65001 >nul
setlocal
set /p "TASK=タスク名または\フォルダ\タスク名: "
set "CONFIRM="
set /p "CONFIRM=実行する場合は RUN と入力: "
if /i not "%CONFIRM%"=="RUN" exit /b 0
schtasks /Run /TN "%TASK%"
