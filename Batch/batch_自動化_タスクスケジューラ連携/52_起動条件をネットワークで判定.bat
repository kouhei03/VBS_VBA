@echo off
chcp 65001 >nul
setlocal
set /p "HOST=確認するホスト: "
set /p "BAT=疎通時に実行するBAT: "
ping -n 1 -w 3000 "%HOST%" >nul
if not errorlevel 1 call "%BAT%"
