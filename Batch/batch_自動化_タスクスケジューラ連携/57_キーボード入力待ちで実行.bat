@echo off
chcp 65001 >nul
setlocal
set /p "KEY=待機するキー（例: Y）: "
set /p "BAT=キー検出時に実行するBAT: "
choice /C YN /M "指定キーを待機"
if /i "%KEY%"=="Y" if not errorlevel 2 call "%BAT%"
