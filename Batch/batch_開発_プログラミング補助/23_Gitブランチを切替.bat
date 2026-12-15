@echo off
chcp 65001 >nul
setlocal
set /p "DIR=Gitリポジトリのパス: "
set /p "BRANCH=切替先ブランチ名: "
cd /d "%DIR%"
git switch "%BRANCH%"
