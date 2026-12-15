@echo off
chcp 65001 >nul
setlocal
set /p "SRC=バックアップ元: "
set /p "DST=バックアップ先: "
set "LOG=%USERPROFILE%\Desktop\backup_%date:~-10%.csv"
robocopy "%SRC%" "%DST%" /E /COPY:DAT /DCOPY:DAT /R:2 /W:2 /TEE /V /LOG+:"%LOG%"
echo 差分バックアップとログを記録しました: %LOG%
