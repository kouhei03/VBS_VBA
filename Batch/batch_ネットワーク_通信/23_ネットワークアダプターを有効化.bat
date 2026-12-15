@echo off
chcp 65001 >nul
setlocal
net session >nul 2>&1
if errorlevel 1 echo 管理者として実行してください。 & exit /b 1
set /p "ADAPTER=アダプター名: "
if "%ADAPTER%"=="" exit /b 1
netsh interface set interface "%ADAPTER%" admin=enable
pause
