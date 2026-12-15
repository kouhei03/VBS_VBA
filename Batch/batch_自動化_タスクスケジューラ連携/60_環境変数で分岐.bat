@echo off
chcp 65001 >nul
setlocal
set /p "ENVNAME=環境変数名: "
set /p "VALUE=期待する値: "
set /p "BAT=一致時に実行するBAT: "
call set "ENVVALUE=%%%ENVNAME%%%"
if /i "%ENVVALUE%"=="%VALUE%" call "%BAT%"
