@echo off
chcp 65001 >nul
setlocal
set /p "BAT1=先に実行するBAT: "
set /p "BAT2=成功時に実行するBAT: "
call "%BAT1%"
if not errorlevel 1 call "%BAT2%"
