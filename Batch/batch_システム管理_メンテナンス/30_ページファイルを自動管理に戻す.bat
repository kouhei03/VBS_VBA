@echo off
chcp 65001 >nul
setlocal
net session >nul 2>&1
if errorlevel 1 echo 管理者として実行してください。 & exit /b 1
set "CONFIRM="
set /p "CONFIRM=自動管理へ戻す場合は RESET と入力: "
if /i not "%CONFIRM%"=="RESET" exit /b 0
powershell -NoProfile -Command "$cs=Get-CimInstance Win32_ComputerSystem; Set-CimInstance -InputObject $cs -Property @{AutomaticManagedPagefile=$true}"
echo ページファイルを自動管理へ戻しました。再起動後に反映される場合があります。
pause
