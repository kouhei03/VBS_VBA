@echo off
chcp 65001 >nul
setlocal
set /p "SRC=バックアップ元: "
set /p "DST=バックアップ先（UNC推奨）: "
robocopy "%SRC%" "%DST%" /E /Z /J /COPY:DAT /R:3 /W:5 /IPG:10
