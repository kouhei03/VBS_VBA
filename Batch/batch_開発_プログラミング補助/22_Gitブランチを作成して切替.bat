@echo off
chcp 65001 >nul
setlocal
set /p "DIR=Gitリポジトリのパス: "
set /p "BRANCH=新しいブランチ名: "
cd /d "%DIR%"
git switch -c "%BRANCH%"
