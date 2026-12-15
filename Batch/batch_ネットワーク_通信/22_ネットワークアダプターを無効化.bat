@echo off
chcp 65001 >nul
setlocal
net session >nul 2>&1
if errorlevel 1 echo 管理者として実行してください。 & exit /b 1
set /p "ADAPTER=アダプター名（例: イーサネット）: "
if "%ADAPTER%"=="" exit /b 1
set "CONFIRM="
set /p "CONFIRM=無効化する場合は DISABLE と入力: "
if /i not "%CONFIRM%"=="DISABLE" exit /b 0
netsh interface set interface "%ADAPTER%" admin=disable
pause
