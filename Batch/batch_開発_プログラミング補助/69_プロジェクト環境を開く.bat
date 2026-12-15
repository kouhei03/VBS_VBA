@echo off
chcp 65001 >nul
setlocal
set /p "DIR=プロジェクトフォルダー: "
start "" code "%DIR%"
