@echo off
chcp 65001 >nul
setlocal
set /p "DIR=Gitリポジトリのパス: "
cd /d "%DIR%"
git submodule update --init --recursive
