@echo off
chcp 65001 >nul
setlocal
set /p "DIR=対象フォルダー: "
dir /a-d /o-d /s "%DIR%"
