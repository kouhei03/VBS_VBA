@echo off
chcp 65001 >nul
setlocal
net session >nul 2>&1
if errorlevel 1 echo 管理者として実行してください。 & exit /b 1
set "CONFIRM="
set /p "CONFIRM=ARPキャッシュを削除する場合は CLEAR と入力: "
if /i not "%CONFIRM%"=="CLEAR" exit /b 0
netsh interface ip delete arpcache
pause
