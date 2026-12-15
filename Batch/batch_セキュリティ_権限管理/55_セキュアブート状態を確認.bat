@echo off
chcp 65001 >nul
setlocal
powershell -NoProfile -Command "Confirm-SecureBootUEFI"
pause
