@echo off
chcp 65001 >nul
setlocal
net session >nul 2>&1
if errorlevel 1 echo 管理者として実行してください。 & exit /b 1
set /p "ADAPTER=アダプター名: "
set /p "IP=IPアドレス: "
set /p "MASK=サブネットマスク: "
set /p "GATEWAY=デフォルトゲートウェイ: "
set "CONFIRM="
set /p "CONFIRM=静的IPへ変更する場合は SET と入力: "
if /i not "%CONFIRM%"=="SET" exit /b 0
netsh interface ip set address name="%ADAPTER%" source=static addr=%IP% mask=%MASK% gateway=%GATEWAY%
pause
