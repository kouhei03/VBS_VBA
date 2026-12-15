@echo off
chcp 65001 >nul
setlocal
set /p "CHECK=存在確認するファイルまたはフォルダー: "
set /p "BAT=条件成立時に実行するBAT: "
if exist "%CHECK%" call "%BAT%"
