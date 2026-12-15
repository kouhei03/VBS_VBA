@echo off
chcp 65001 >nul
setlocal
net session >nul 2>&1
if errorlevel 1 echo 管理者として実行してください。 & exit /b 1
set /p "DRIVE=ドライブ（例: C:）: "
manage-bde -protectors -enable "%DRIVE%"
pause
