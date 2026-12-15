@echo off
chcp 65001 >nul
setlocal
set /p "SRC=同期元: "
set /p "DST=同期先: "
for /f "delims=" %%D in ('powershell -NoProfile -Command "(Get-Date).ToString('yyyyMMdd')"') do set "DAY=%%D"
set "LOGDIR=%USERPROFILE%\Desktop\backup_logs\%DAY%"
if not exist "%LOGDIR%" mkdir "%LOGDIR%"
robocopy "%SRC%" "%DST%" /E /COPY:DAT /R:2 /W:2 /LOG:"%LOGDIR%\sync.log"
