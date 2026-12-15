@echo off
chcp 65001 >nul
setlocal
reg query "HKLM\SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\System" /v EnableLUA
pause
