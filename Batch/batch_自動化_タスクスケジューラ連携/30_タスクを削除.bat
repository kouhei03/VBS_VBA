@echo off
chcp 65001 >nul
setlocal
set /p "TASK=タスク名または\フォルダ\タスク名: "
set "CONFIRM="
set /p "CONFIRM=削除する場合は DELETE と入力: "
if /i not "%CONFIRM%"=="DELETE" exit /b 0
schtasks /Delete /TN "%TASK%" /F
