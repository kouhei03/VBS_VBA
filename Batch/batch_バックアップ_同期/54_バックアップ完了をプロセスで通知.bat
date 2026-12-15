@echo off
chcp 65001 >nul
setlocal
set /p "SRC=同期元: "
set /p "DST=同期先: "
robocopy "%SRC%" "%DST%" /E /COPY:DAT /R:2 /W:2
powershell -NoProfile -Command "Get-Process | Select-Object -First 1 | Out-Null"
echo バックアップ完了
