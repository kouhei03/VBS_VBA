@echo off
chcp 65001 >nul
setlocal
net session >nul 2>&1
if errorlevel 1 echo 管理者として実行してください。 & exit /b 1
set /p "TARGET=除外するフォルダー: "
if not exist "%TARGET%\*" echo フォルダーが見つかりません。 & exit /b 1
powershell -NoProfile -Command "Add-MpPreference -ExclusionPath '%TARGET%'"
pause
