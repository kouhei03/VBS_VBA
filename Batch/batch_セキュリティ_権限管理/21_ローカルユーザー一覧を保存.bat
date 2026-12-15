@echo off
chcp 65001 >nul
setlocal
set "OUT=%USERPROFILE%\Desktop\local_users.txt"
net user >"%OUT%"
pause
