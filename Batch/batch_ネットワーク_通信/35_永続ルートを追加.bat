@echo off
chcp 65001 >nul
setlocal
net session >nul 2>&1
if errorlevel 1 echo 管理者として実行してください。 & exit /b 1
set /p "DEST=宛先ネットワーク: "
set /p "MASK=サブネットマスク: "
set /p "GATEWAY=ゲートウェイ: "
route add %DEST% mask %MASK% %GATEWAY% -p
pause
