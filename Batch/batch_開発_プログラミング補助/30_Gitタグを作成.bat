@echo off
chcp 65001 >nul
setlocal
set /p "DIR=Gitリポジトリのパス: "
set /p "TAG=タグ名: "
set "CONFIRM="
set /p "CONFIRM=タグを作成する場合は TAG と入力: "
if /i not "%CONFIRM%"=="TAG" exit /b 0
cd /d "%DIR%"
git tag "%TAG%"
