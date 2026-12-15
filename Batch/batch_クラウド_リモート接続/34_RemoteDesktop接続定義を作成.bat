@echo off
chcp 65001 >nul
setlocal
set /p "NAME=接続名: "
set /p "HOST=接続先ホスト: "
set /p "USER_NAME=ユーザー名（空欄可）: "
if "%NAME%"=="" exit /b 1
set "FILE=%USERPROFILE%\Desktop\%NAME%.rdp"
(
echo full address:s:%HOST%
echo prompt for credentials:i:1
if not "%USER_NAME%"=="" echo username:s:%USER_NAME%
)>"%FILE%"
echo RDPファイルを作成しました: %FILE%
start "" "%FILE%"
