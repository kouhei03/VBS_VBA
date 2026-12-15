@echo off
chcp 65001 >nul
setlocal
set /p "LIST=BAT一覧テキスト（1行1パス）: "
for /f "usebackq delims=" %%B in ("%LIST%") do start "" cmd /c "%%B"
