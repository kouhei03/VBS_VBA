@echo off
chcp 65001 >nul
setlocal
echo 1: DNSキャッシュ
echo 2: ARPキャッシュ
echo 3: Windowsキャッシュ一覧確認
set /p "ACTION=操作を選択 (1-3): "
if "%ACTION%"=="1" ipconfig /flushdns
if "%ACTION%"=="2" netsh interface ip delete arpcache
if "%ACTION%"=="3" dir /a "%LOCALAPPDATA%\Microsoft\Windows\INetCache"
pause
