@echo off
chcp 65001 >nul
setlocal
where ssh-agent >nul 2>&1
if errorlevel 1 echo OpenSSHが必要です。 & exit /b 1
ssh-agent
ssh-add
pause
