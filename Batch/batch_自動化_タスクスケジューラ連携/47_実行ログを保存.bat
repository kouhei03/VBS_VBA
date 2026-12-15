@echo off
chcp 65001 >nul
setlocal
set /p "BAT=実行するBATのフルパス: "
set "LOG=%USERPROFILE%\Desktop\automation_%date:~-10%.log"
call "%BAT%" >>"%LOG%" 2>&1
echo 実行ログを保存しました: %LOG%
