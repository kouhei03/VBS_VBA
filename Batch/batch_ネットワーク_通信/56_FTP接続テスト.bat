@echo off
chcp 65001 >nul
setlocal
set /p "HOST=FTPホスト名またはIP: "
set /p "USER_NAME=ユーザー名: "
if "%HOST%"=="" exit /b 1
echo FTP接続を開始します。秘密情報はコマンド履歴へ残さないでください。
ftp "%HOST%"
