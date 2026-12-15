@echo off
chcp 65001 >nul
setlocal
powershell -NoProfile -Command "$a=Get-NetAdapterStatistics | Where-Object {$_.Name -notmatch 'Loopback'} | Sort-Object ReceivedBytes,SentBytes -Descending | Select-Object -First 1; $a | Format-List"
pause
