@echo off
chcp 65001 >nul
setlocal
set /p "HOST=診断対象ホスト（空欄可）: "
set "OUT=%USERPROFILE%\Desktop\network_diagnostic.txt"
echo ネットワーク診断レポート >"%OUT%"
echo 日時: %DATE% %TIME% >>"%OUT%"
ipconfig /all >>"%OUT%" 2>&1
route print >>"%OUT%" 2>&1
arp -a >>"%OUT%" 2>&1
netstat -ano >>"%OUT%" 2>&1
if not "%HOST%"=="" (
  nslookup "%HOST%" >>"%OUT%" 2>&1
  tracert -d -h 15 "%HOST%" >>"%OUT%" 2>&1
)
echo 診断レポートを保存しました: %OUT%
start "" notepad.exe "%OUT%"
