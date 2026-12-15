@echo off
chcp 65001 >nul
setlocal
echo 1: 現在のユーザー
echo 2: 全ユーザー
set /p "ACTION=対象を選択 (1-2): "
if "%ACTION%"=="1" start "" "%APPDATA%\Microsoft\Windows\Start Menu\Programs\Startup"
if "%ACTION%"=="2" start "" "%ProgramData%\Microsoft\Windows\Start Menu\Programs\Startup"
