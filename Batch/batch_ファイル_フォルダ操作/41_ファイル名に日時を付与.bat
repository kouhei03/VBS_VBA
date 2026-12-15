@echo off
chcp 65001 >nul
setlocal
set /p "DIR=対象フォルダー: "
set /p "PATTERN=対象パターン（例: *.txt）: "
for /f "delims=" %%S in ('powershell -NoProfile -Command "(Get-Date).ToString('yyyyMMdd_HHmmss')"') do set "STAMP=%%S"
for %%F in ("%DIR%\%PATTERN%") do ren "%%F" "%%~nF_%STAMP%%%~xF"
