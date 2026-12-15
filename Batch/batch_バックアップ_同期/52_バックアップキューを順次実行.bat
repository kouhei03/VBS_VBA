@echo off
chcp 65001 >nul
setlocal
set "QUEUE=%USERPROFILE%\Desktop\backup_queue.txt"
if not exist "%QUEUE%" echo キューファイルがありません。 & exit /b 1
for /f "usebackq delims=" %%C in ("%QUEUE%") do call %%C
