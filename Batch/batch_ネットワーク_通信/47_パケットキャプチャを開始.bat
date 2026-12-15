@echo off
chcp 65001 >nul
setlocal
net session >nul 2>&1
if errorlevel 1 echo 管理者として実行してください。 & exit /b 1
where pktmon.exe >nul 2>&1
if errorlevel 1 echo pktmonが必要です。 & exit /b 1
set "OUT=%USERPROFILE%\Desktop\pktmon"
pktmon start --etw -m real-time
