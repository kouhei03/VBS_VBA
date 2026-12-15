@echo off
chcp 65001 >nul
setlocal
net session >nul 2>&1
if errorlevel 1 echo 管理者として実行してください。 & exit /b 1
set /p "DISK=ディスク番号: "
echo select disk %DISK%>"%TEMP%\disk_online.txt"
echo online disk>>"%TEMP%\disk_online.txt"
diskpart /s "%TEMP%\disk_online.txt"
del /q "%TEMP%\disk_online.txt"
