@echo off
chcp 65001 >nul
setlocal
set /p "DIR=バックアップフォルダー: "
dir /a-d /o-d /s "%DIR%"
