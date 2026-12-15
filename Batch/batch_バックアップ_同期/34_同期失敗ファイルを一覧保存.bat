@echo off
chcp 65001 >nul
setlocal
set /p "SRC=同期元: "
set /p "DST=同期先: "
set "LOG=%USERPROFILE%\Desktop\sync_failures.txt"
robocopy "%SRC%" "%DST%" /E /COPY:DAT /R:1 /W:1 /TEE /LOG:"%LOG%"
echo 同期ログを保存しました: %LOG%
