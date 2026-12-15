@echo off
chcp 65001 >nul
setlocal
set "OUT=%USERPROFILE%\Desktop\process_before_restart.txt"
tasklist /V >"%OUT%"
echo プロセス一覧を保存しました: %OUT%
set "CONFIRM="
set /p "CONFIRM=再起動する場合は RESTART と入力: "
if /i "%CONFIRM%"=="RESTART" shutdown /r /t 10
pause
