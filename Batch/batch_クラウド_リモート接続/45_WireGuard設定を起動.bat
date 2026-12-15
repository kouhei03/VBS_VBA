@echo off
chcp 65001 >nul
setlocal
net session >nul 2>&1
if errorlevel 1 echo 管理者として実行してください。 & exit /b 1
set /p "PROFILE=WireGuardトンネル名: "
if "%PROFILE%"=="" exit /b 1
where wg.exe >nul 2>&1
if errorlevel 1 where wireguard.exe >nul 2>&1
if errorlevel 1 echo WireGuardが見つかりません。 & exit /b 1
wireguard.exe /installtunnelservice "%PROFILE%"
pause
