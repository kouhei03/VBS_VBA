@echo off
chcp 65001 >nul
setlocal
set /p "TASK=タスク名または\フォルダ\タスク名: "
if "%TASK%"=="" exit /b 1
schtasks /Change /TN "%TASK%" /ENABLE
if errorlevel 1 exit /b 1
echo タスクを再開しました。
pause
