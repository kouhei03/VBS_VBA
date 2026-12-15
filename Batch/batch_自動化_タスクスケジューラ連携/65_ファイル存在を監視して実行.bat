@echo off
chcp 65001 >nul
setlocal
set /p "FILE=監視するファイル: "
set /p "BAT=検出後に実行するBAT: "
:wait
if exist "%FILE%" call "%BAT%" & exit /b 0
timeout /t 5 /nobreak >nul
goto wait
