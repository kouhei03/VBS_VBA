@echo off
chcp 65001 >nul
setlocal
set /p "SRC=バックアップ元: "
set /p "DST=世代保存ルート: "
for /f "delims=" %%S in ('powershell -NoProfile -Command "(Get-Date).ToString('yyyyMMdd_HHmmss')"') do set "STAMP=%%S"
robocopy "%SRC%" "%DST%\%STAMP%" /E /COPY:DAT /R:2 /W:2
