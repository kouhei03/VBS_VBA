@echo off
chcp 65001 >nul
setlocal
set /p "TASK=タスク名: "
set "OUT=%USERPROFILE%\Desktop\task_export.xml"
schtasks /Query /TN "%TASK%" /XML >"%OUT%"
