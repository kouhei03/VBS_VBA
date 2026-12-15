@echo off
chcp 65001 >nul
setlocal
pnputil /scan-devices
pause
