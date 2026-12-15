@echo off
chcp 65001 >nul
setlocal
set /p "DIR=Gitリポジトリのパス: "
set /p "STASH=復元するstash（例: stash@{0}）: "
cd /d "%DIR%"
git stash pop "%STASH%"
