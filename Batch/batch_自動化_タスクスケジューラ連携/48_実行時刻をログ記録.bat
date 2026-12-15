@echo off
chcp 65001 >nul
setlocal
set "LOG=%USERPROFILE%\Desktop\automation_history.log"
echo 開始 %DATE% %TIME%>>"%LOG%"
set /p "BAT=実行するBATのフルパス: "
call "%BAT%"
echo 終了 %DATE% %TIME% エラー=%errorlevel%>>"%LOG%"
