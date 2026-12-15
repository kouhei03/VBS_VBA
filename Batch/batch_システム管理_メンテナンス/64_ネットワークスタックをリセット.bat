@echo off
chcp 65001 >nul
setlocal
net session >nul 2>&1
if errorlevel 1 echo 管理者として実行してください。 & exit /b 1
set "CONFIRM="
set /p "CONFIRM=ネットワークスタックをリセットする場合は RESET と入力: "
if /i not "%CONFIRM%"=="RESET" exit /b 0
netsh winsock reset
netsh int ip reset
ipconfig /release
ipconfig /renew
ipconfig /flushdns
echo 再起動後に反映される場合があります。
pause
