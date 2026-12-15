@echo off
chcp 65001 >nul
setlocal
pnputil /enum-drivers
pause
