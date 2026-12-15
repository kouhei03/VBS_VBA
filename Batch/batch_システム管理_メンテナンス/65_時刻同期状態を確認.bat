@echo off
chcp 65001 >nul
setlocal
w32tm /query /status
w32tm /query /source
pause
