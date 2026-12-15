@echo off
chcp 65001 >nul
setlocal
set /p "TASK=タスク名: "
set /p "BAT=実行するBATのフルパス: "
set /p "DAY=曜日（MON/TUE/WED/THU/FRI/SAT/SUN）: "
if not exist "%BAT%" echo BATが見つかりません。 & exit /b 1
schtasks /Create /TN "%TASK%" /TR "\"%BAT%\"" /SC WEEKLY /D %DAY%
