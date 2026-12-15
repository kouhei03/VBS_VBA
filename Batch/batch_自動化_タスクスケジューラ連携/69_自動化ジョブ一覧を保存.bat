@echo off
chcp 65001 >nul
setlocal
set "OUT=%USERPROFILE%\Desktop\automation_jobs.txt"
schtasks /Query /FO LIST /V >"%OUT%"
start "" notepad.exe "%OUT%"
