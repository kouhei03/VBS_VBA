@echo off
chcp 65001 >nul
setlocal
set /p "BAT1=先に実行するBAT: "
set /p "BAT2=失敗時に実行するBAT: "
call "%BAT1%"
if errorlevel 1 call "%BAT2%"
