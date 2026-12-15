@echo off
chcp 65001 >nul
setlocal
set /p "NAME=接続名: "
set /p "HOST=接続先ホスト: "
set /p "USER_NAME=ユーザー名: "
set /p "PORT=ポート（通常22）: "
if "%PORT%"=="" set "PORT=22"
set "FILE=%USERPROFILE%\Desktop\%NAME%.ssh.txt"
(echo Host %NAME%& echo   HostName %HOST%& echo   User %USER_NAME%& echo   Port %PORT%& echo   ServerAliveInterval 60)>"%FILE%"
echo SSH設定を作成しました: %FILE%
pause
