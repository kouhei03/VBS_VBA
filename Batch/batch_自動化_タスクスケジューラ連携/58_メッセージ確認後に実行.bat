@echo off
chcp 65001 >nul
setlocal
set /p "BAT=確認後に実行するBAT: "
set "CONFIRM="
set /p "CONFIRM=実行する場合は RUN と入力: "
if /i "%CONFIRM%"=="RUN" call "%BAT%"
