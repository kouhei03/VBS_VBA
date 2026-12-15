@echo off
chcp 65001 >nul
setlocal
set "OUT=%USERPROFILE%\Desktop\backup_diagnostic.txt"
set /p "SRC=バックアップ元: "
set /p "DST=バックアップ先: "
echo バックアップ診断 >"%OUT%"
echo 日時: %DATE% %TIME% >>"%OUT%"
echo 元: %SRC% >>"%OUT%"
echo 先: %DST% >>"%OUT%"
robocopy "%SRC%" "%DST%" /L /E /COPY:DAT /R:1 /W:1 >>"%OUT%"
start "" notepad.exe "%OUT%"
