@echo off
chcp 65001 >nul
setlocal
set /p "SRC=移動元フォルダー: "
set /p "DST=移動先フォルダー: "
set /p "PATTERN=対象パターン: "
if not exist "%DST%" mkdir "%DST%"
move /y "%SRC%\%PATTERN%" "%DST%"
