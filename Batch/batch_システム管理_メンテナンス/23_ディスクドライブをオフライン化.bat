@echo off
chcp 65001 >nul
setlocal
net session >nul 2>&1
if errorlevel 1 echo 管理者として実行してください。 & exit /b 1
set /p "DISK=ディスク番号（diskpartで確認）: "
set "CONFIRM="
set /p "CONFIRM=オフライン化する場合は OFFLINE と入力: "
if /i not "%CONFIRM%"=="OFFLINE" exit /b 0
echo select disk %DISK%> "%TEMP%\disk_offline.txt"
echo offline disk>> "%TEMP%\disk_offline.txt"
diskpart /s "%TEMP%\disk_offline.txt"
del /q "%TEMP%\disk_offline.txt"
