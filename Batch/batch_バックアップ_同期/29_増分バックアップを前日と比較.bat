@echo off
chcp 65001 >nul
setlocal
set /p "SRC=バックアップ元: "
set /p "DST=バックアップ先: "
robocopy "%SRC%" "%DST%" /E /XO /COPY:DAT /R:2 /W:2
