@echo off
chcp 65001 >nul
setlocal
set /p "HOST=リモートホスト名またはIP: "
set /p "USER_NAME=ドメイン\ユーザー名: "
set /p "COMMAND=実行するコマンド: "
if "%HOST%"=="" exit /b 1
winrs -r:"%HOST%" -u:"%USER_NAME%" "%COMMAND%"
pause
