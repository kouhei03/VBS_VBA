@echo off
chcp 65001 >nul
setlocal
set /p "TARGET=接続先（user@host）: "
set "OUT=%USERPROFILE%\Desktop\ssh_session.log"
if "%TARGET%"=="" exit /b 1
echo SSH接続開始: %DATE% %TIME% >>"%OUT%"
ssh -v "%TARGET%" >>"%OUT%" 2>&1
echo 詳細ログを保存しました: %OUT%
pause
