@echo off
chcp 65001 >nul
setlocal
set /p "DIR=Gitリポジトリのパス: "
set /p "REMOTE=リモート名（例: origin）: "
set /p "URL=新しいURL: "
cd /d "%DIR%"
git remote set-url "%REMOTE%" "%URL%"
