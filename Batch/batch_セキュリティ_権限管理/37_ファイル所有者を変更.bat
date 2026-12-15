@echo off
chcp 65001 >nul
setlocal
net session >nul 2>&1
if errorlevel 1 echo 管理者として実行してください。 & exit /b 1
set /p "TARGET=ファイルまたはフォルダーのフルパス: "
set /p "OWNER=新しい所有者（例: Administrators）: "
if not exist "%TARGET%" echo 対象が見つかりません。 & exit /b 1
set "CONFIRM="
set /p "CONFIRM=所有者を変更する場合は OWNER と入力: "
if /i not "%CONFIRM%"=="OWNER" exit /b 0
icacls "%TARGET%" /setowner "%OWNER%"
pause
