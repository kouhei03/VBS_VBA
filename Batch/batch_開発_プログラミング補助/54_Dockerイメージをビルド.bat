@echo off
chcp 65001 >nul
setlocal
set /p "DIR=ビルドコンテキスト: "
set /p "TAG=イメージタグ: "
docker build -t "%TAG%" "%DIR%"
