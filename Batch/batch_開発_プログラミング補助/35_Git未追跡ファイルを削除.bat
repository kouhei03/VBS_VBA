@echo off
chcp 65001 >nul
setlocal
set /p "DIR=Gitリポジトリのパス: "
set "CONFIRM="
set /p "CONFIRM=git cleanを実行する場合は CLEAN と入力: "
if /i not "%CONFIRM%"=="CLEAN" exit /b 0
cd /d "%DIR%"
git clean -nd
git clean -fd
