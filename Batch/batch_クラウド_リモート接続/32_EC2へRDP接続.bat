@echo off
chcp 65001 >nul
setlocal
set /p "HOST=EC2のパブリックIPまたはDNS名: "
set /p "USER_NAME=ログオンユーザー名（空欄可）: "
if "%HOST%"=="" exit /b 1
if "%USER_NAME%"=="" start "" mstsc /v:"%HOST%" else start "" mstsc /v:"%HOST%" /u:"%USER_NAME%"
