@echo off
chcp 65001 >nul
setlocal
set /p "LOG=ログファイル: "
set /p "OUT=本文テキストの出力先: "
copy /y "%LOG%" "%OUT%" >nul
start "" notepad.exe "%OUT%"
