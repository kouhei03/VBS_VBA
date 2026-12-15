@echo off
chcp 65001 >nul
setlocal
set /p "FILE=バックアップするファイル: "
set /p "DST=世代保存フォルダー: "
for /f "delims=" %%S in ('powershell -NoProfile -Command "(Get-Date).ToString('yyyyMMdd_HHmmss')"') do set "STAMP=%%S"
if not exist "%DST%" mkdir "%DST%"
copy /b /y "%FILE%" "%DST%\%~n1_%STAMP%%~x1"
