@echo off
chcp 65001 >nul
setlocal
set /p "SRC=同期元: "
set /p "DST=同期先: "
robocopy "%SRC%" "%DST%" /E /COPY:DAT /R:2 /W:2
if errorlevel 8 (echo バックアップ失敗 & exit /b 1) else echo バックアップ成功
