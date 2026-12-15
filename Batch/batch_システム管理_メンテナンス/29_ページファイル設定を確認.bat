@echo off
chcp 65001 >nul
setlocal
wmic pagefile list full
pause
