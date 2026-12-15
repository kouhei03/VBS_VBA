@echo off
chcp 65001 >nul
setlocal
set "OUT=%USERPROFILE%\Desktop\data_jobs.txt"
schtasks /Query /FO TABLE /V >"%OUT%"
start "" notepad.exe "%OUT%"
