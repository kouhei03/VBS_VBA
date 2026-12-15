@echo off
chcp 65001 >nul
setlocal
net session >nul 2>&1
if errorlevel 1 echo 管理者として実行してください。 & exit /b 1
set /p "DRIVE=ドライブ（例: C:）: "
set "CONFIRM="
set /p "CONFIRM=保護を一時停止する場合は SUSPEND と入力: "
if /i not "%CONFIRM%"=="SUSPEND" exit /b 0
manage-bde -protectors -disable "%DRIVE%"
pause
