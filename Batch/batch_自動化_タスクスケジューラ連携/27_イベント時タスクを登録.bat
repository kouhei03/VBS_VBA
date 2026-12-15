@echo off
chcp 65001 >nul
setlocal
set /p "TASK=タスク名: "
set /p "BAT=実行するBATのフルパス: "
set /p "CHANNEL=イベントログ名（例: System）: "
set /p "ID=イベントID: "
if not exist "%BAT%" echo BATが見つかりません。 & exit /b 1
schtasks /Create /TN "%TASK%" /TR "\"%BAT%\"" /SC ONEVENT /EC "%CHANNEL%" /MO "*[System[(EventID=%ID%)]]"
