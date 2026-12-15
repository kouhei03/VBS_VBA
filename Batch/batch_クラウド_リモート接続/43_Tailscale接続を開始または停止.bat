@echo off
chcp 65001 >nul
setlocal
where tailscale >nul 2>&1
if errorlevel 1 echo Tailscaleが必要です。 & exit /b 1
echo 1: 接続
echo 2: 切断
set /p "ACTION=操作を選択 (1-2): "
if "%ACTION%"=="1" tailscale up
if "%ACTION%"=="2" tailscale down
pause
