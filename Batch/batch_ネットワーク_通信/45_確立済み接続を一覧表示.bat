@echo off
chcp 65001 >nul
setlocal
netstat -an | find "ESTABLISHED"
pause
