@echo off
chcp 65001 >nul
setlocal
set /p "TASK=タスク名: "
set /p "BAT=バックアップBATのフルパス: "
set /p "TIME=実行時刻（例: 21:00）: "
if not exist "%BAT%" echo BATが見つかりません。 & exit /b 1
schtasks /Create /TN "%TASK%" /TR "\"%BAT%\"" /SC DAILY /ST "%TIME%"
