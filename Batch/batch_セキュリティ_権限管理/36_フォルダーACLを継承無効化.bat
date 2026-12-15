@echo off
chcp 65001 >nul
setlocal
net session >nul 2>&1
if errorlevel 1 echo 管理者として実行してください。 & exit /b 1
set /p "TARGET=フォルダーのフルパス: "
if not exist "%TARGET%\*" echo フォルダーが見つかりません。 & exit /b 1
set "CONFIRM="
set /p "CONFIRM=継承を無効化する場合は INHERIT と入力: "
if /i not "%CONFIRM%"=="INHERIT" exit /b 0
icacls "%TARGET%" /inheritance:r
pause
