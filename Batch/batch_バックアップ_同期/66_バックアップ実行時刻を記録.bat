@echo off
chcp 65001 >nul
setlocal
set "LOG=%USERPROFILE%\Desktop\backup_history.log"
set /p "SRC=同期元: "
set /p "DST=同期先: "
echo %DATE% %TIME% SRC=%SRC% DST=%DST%>>"%LOG%"
robocopy "%SRC%" "%DST%" /E /COPY:DAT /R:2 /W:2
