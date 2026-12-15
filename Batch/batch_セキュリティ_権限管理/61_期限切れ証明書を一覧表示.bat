@echo off
chcp 65001 >nul
setlocal
powershell -NoProfile -Command "$now=Get-Date; Get-ChildItem Cert:\LocalMachine -Recurse | Where-Object {$_.NotAfter -and $_.NotAfter -lt $now} | Select-Object PSParentPath,Subject,Issuer,NotAfter,Thumbprint | Format-Table -Wrap"
pause
