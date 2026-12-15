@echo off
chcp 65001 >nul
setlocal
echo 1: Git状態
echo 2: Docker状態
echo 3: 開発ツール診断
set /p "ACTION=操作を選択 (1-3): "
if "%ACTION%"=="1" git status
if "%ACTION%"=="2" docker ps -a
if "%ACTION%"=="3" dotnet --info
