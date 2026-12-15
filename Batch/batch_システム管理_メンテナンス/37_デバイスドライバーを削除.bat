@echo off
chcp 65001 >nul
setlocal
net session >nul 2>&1
if errorlevel 1 echo 管理者として実行してください。 & exit /b 1
set /p "PUBLISHED=削除する公開名（例: oem12.inf）: "
set "CONFIRM="
set /p "CONFIRM=削除する場合は REMOVE と入力: "
if /i not "%CONFIRM%"=="REMOVE" exit /b 0
pnputil /delete-driver "%PUBLISHED%" /uninstall /force
pause
