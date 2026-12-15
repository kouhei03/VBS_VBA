@echo off
chcp 65001 >nul
setlocal
netsh interface ipv6 show neighbors
pause
