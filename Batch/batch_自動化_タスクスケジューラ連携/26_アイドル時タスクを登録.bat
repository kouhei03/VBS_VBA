@echo off
chcp 65001 >nul
setlocal
set /p "TASK=タスク名: "
set /p "BAT=実行するBATのフルパス: "
if not exist "%BAT%" echo BATが見つかりません。 & exit /b 1
schtasks /Create /TN "%TASK%" /TR "\"%BAT%\"" /SC ONEVENT /EC System
