@echo off
chcp 65001 >nul
setlocal
set /p "BAT=子BATのフルパス: "
set /p "ARGS=引数: "
call "%BAT%" %ARGS%
