@echo off
chcp 65001 >nul
setlocal
set "LOG=%USERPROFILE%\Desktop\backup_history.log"
if exist "%LOG%" start "" notepad.exe "%LOG%" else echo 履歴がありません。
