@echo off
chcp 65001 >nul
setlocal
net session >nul 2>&1
if errorlevel 1 echo 管理者として実行してください。 & exit /b 1
set /p "ADAPTER=アダプター名: "
set /p "DNS1=優先DNS: "
set /p "DNS2=代替DNS（空欄可）: "
if "%ADAPTER%"=="" exit /b 1
netsh interface ip set dns name="%ADAPTER%" source=static address=%DNS1% validate=no
if not "%DNS2%"=="" netsh interface ip add dns name="%ADAPTER%" address=%DNS2% index=2 validate=no
pause
