@echo off
chcp 65001 >nul
setlocal
powershell -NoProfile -Command "Get-DnsClientServerAddress | Select-Object InterfaceAlias,AddressFamily,ServerAddresses | Format-Table -Wrap"
pause
