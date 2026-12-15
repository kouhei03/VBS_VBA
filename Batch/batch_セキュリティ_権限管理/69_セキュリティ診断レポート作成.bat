@echo off
chcp 65001 >nul
setlocal
set "OUT=%USERPROFILE%\Desktop\security_diagnostic.txt"
echo セキュリティ診断レポート >"%OUT%"
echo 日時: %DATE% %TIME% >>"%OUT%"
net accounts >>"%OUT%" 2>&1
net localgroup Administrators >>"%OUT%" 2>&1
netsh advfirewall show allprofiles >>"%OUT%" 2>&1
powershell -NoProfile -Command "Get-MpComputerStatus | Select-Object AntivirusEnabled,RealTimeProtectionEnabled,BehaviorMonitorEnabled,AntivirusSignatureLastUpdated" >>"%OUT%" 2>&1
echo 診断レポートを保存しました: %OUT%
start "" notepad.exe "%OUT%"
