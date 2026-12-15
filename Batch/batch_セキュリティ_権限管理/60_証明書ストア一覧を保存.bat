@echo off
chcp 65001 >nul
setlocal
set "OUT=%USERPROFILE%\Desktop\certificates.txt"
powershell -NoProfile -Command "Get-ChildItem Cert:\LocalMachine -Recurse | Select-Object PSParentPath,Subject,Issuer,NotBefore,NotAfter,Thumbprint | Format-Table -Wrap" >"%OUT%"
echo 証明書一覧を保存しました: %OUT%
start "" notepad.exe "%OUT%"
