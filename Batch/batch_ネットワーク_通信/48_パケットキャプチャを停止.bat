@echo off
chcp 65001 >nul
setlocal
pktmon stop
pktmon format %SystemRoot%\System32\PktMon.etl -o "%USERPROFILE%\Desktop\pktmon.txt"
pause
