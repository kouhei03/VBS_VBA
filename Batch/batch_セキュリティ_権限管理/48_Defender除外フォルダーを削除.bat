@echo off
chcp 65001 >nul
setlocal
net session >nul 2>&1
if errorlevel 1 echo 管理者として実行してください。 & exit /b 1
set /p "TARGET=除外解除するフォルダー: "
if "%TARGET%"=="" exit /b 1
set "CONFIRM="
set /p "CONFIRM=除外を削除する場合は REMOVE と入力: "
if /i not "%CONFIRM%"=="REMOVE" exit /b 0
powershell -NoProfile -Command "Remove-MpPreference -ExclusionPath '%TARGET%'"
pause
