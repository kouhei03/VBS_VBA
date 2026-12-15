@echo off
chcp 65001 >nul
setlocal
set /p "DIR=Gitリポジトリのパス: "
cd /d "%DIR%"
git status --porcelain=v1
