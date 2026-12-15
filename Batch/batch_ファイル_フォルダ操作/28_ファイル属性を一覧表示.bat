@echo off
chcp 65001 >nul
setlocal
set /p "FILE=対象ファイル: "
attrib "%FILE%"
