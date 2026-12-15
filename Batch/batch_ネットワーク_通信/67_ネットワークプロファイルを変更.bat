@echo off
chcp 65001 >nul
setlocal
net session >nul 2>&1
if errorlevel 1 echo 管理者として実行してください。 & exit /b 1
set /p "PROFILE=接続名またはインターフェイス名: "
set /p "CATEGORY=PrivateまたはPublicまたはDomain: "
if "%PROFILE%"=="" exit /b 1
powershell -NoProfile -Command "Set-NetConnectionProfile -Name '%PROFILE%' -NetworkCategory %CATEGORY%"
pause
