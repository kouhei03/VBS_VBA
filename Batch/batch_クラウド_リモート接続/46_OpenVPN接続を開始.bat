@echo off
chcp 65001 >nul
setlocal
net session >nul 2>&1
if errorlevel 1 echo 管理者として実行してください。 & exit /b 1
set /p "CONFIG=OpenVPN .ovpnファイルのフルパス: "
if not exist "%CONFIG%" echo 設定ファイルが見つかりません。 & exit /b 1
where openvpn.exe >nul 2>&1
if errorlevel 1 echo OpenVPNが見つかりません。 & exit /b 1
openvpn.exe --config "%CONFIG%"
