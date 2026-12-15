@echo off
chcp 65001 >nul
setlocal
set "OUT=%USERPROFILE%\Desktop\automation_diagnostic.txt"
echo 自動化ジョブ診断 >"%OUT%"
echo 日時: %DATE% %TIME% >>"%OUT%"
schtasks /Query /FO TABLE /V >>"%OUT%" 2>&1
start "" notepad.exe "%OUT%"
