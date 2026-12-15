@echo off
chcp 65001 >nul
setlocal
net session >nul 2>&1
if errorlevel 1 echo 管理者として実行してください。 & exit /b 1
set /p "DEST=削除する宛先ネットワーク: "
set "CONFIRM="
set /p "CONFIRM=ルートを削除する場合は DELETE と入力: "
if /i not "%CONFIRM%"=="DELETE" exit /b 0
route delete %DEST%
pause
