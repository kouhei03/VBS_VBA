@echo off
chcp 65001 >nul
setlocal
set /p "DIR=Gitリポジトリのパス: "
set /p "MESSAGE=stashメッセージ（任意）: "
cd /d "%DIR%"
git stash push -m "%MESSAGE%"
