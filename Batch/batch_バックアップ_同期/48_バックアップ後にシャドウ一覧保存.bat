@echo off
chcp 65001 >nul
setlocal
set "OUT=%USERPROFILE%\Desktop\vss_shadows.txt"
vssadmin list shadows >"%OUT%"
start "" notepad.exe "%OUT%"
