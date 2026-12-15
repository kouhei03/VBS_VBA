@echo off
chcp 65001 >nul
setlocal
set /p "USER_NAME=ユーザー名（DOMAIN\User または .\User）: "
set /p "APP=起動するアプリの exe パスまたはコマンド: "
if "%USER_NAME%"=="" exit /b 1
echo 管理者権限を持つ現在のセッションで資格情報を確認します。
runas /user:"%USER_NAME%" "%APP%"
pause
