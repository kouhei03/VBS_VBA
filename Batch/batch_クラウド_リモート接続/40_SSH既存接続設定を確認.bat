@echo off
chcp 65001 >nul
setlocal
set "CONFIG=%USERPROFILE%\.ssh\config"
if not exist "%CONFIG%" echo SSH設定ファイルがありません。 & exit /b 1
set /p "TARGET=接続名またはホスト名: "
if "%TARGET%"=="" exit /b 1
ssh -G "%TARGET%"
pause
