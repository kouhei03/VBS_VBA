@echo off
chcp 65001 >nul
setlocal
echo 1: 起動
echo 2: 停止
set "ACTION="
set /p "ACTION=操作を選択: "
if "%ACTION%"=="1" start microsoft.windows.camera:
if "%ACTION%"=="2" taskkill /F /T /IM WindowsCamera.exe
pause
