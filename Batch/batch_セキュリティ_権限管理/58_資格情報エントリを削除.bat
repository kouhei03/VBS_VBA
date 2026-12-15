@echo off
chcp 65001 >nul
setlocal
set /p "TARGET=資格情報ターゲット名: "
if "%TARGET%"=="" exit /b 1
set "CONFIRM="
set /p "CONFIRM=削除する場合は DELETE と入力: "
if /i not "%CONFIRM%"=="DELETE" exit /b 0
cmdkey /delete:"%TARGET%"
pause
