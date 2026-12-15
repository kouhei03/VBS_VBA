@echo off
chcp 65001 >nul
setlocal
powershell -NoProfile -Command "Get-Tpm | Format-List"
pause
