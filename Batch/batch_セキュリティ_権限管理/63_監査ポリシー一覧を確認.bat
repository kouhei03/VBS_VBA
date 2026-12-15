@echo off
chcp 65001 >nul
setlocal
auditpol /get /category:* 
pause
