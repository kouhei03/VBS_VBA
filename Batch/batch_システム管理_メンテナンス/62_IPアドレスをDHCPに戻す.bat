@echo off
chcp 65001 >nul
setlocal
net session >nul 2>&1
if errorlevel 1 echo 管理者として実行してください。 & exit /b 1
set /p "ADAPTER=アダプター名（例: イーサネット）: "
if "%ADAPTER%"=="" exit /b 1
set "CONFIRM="
set /p "CONFIRM=DHCPへ戻す場合は DHCP と入力: "
if /i not "%CONFIRM%"=="DHCP" exit /b 0
netsh interface ip set address name="%ADAPTER%" source=dhcp
netsh interface ip set dns name="%ADAPTER%" source=dhcp
pause
