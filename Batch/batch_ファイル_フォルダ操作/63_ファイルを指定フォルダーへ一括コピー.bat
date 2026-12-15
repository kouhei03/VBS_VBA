@echo off
chcp 65001 >nul
setlocal
set /p "SRC=コピー元フォルダー: "
set /p "DST=コピー先フォルダー: "
set /p "PATTERN=対象パターン: "
xcopy "%SRC%\%PATTERN%" "%DST%" /E /I /Y
