@echo off
chcp 65001 >nul
setlocal
set /p "LINK=ショートカット (.lnk) のフルパス: "
if "%LINK%"=="" exit /b 1
if not exist "%LINK%" echo ショートカットが見つかりません。 & exit /b 1
start "" "%LINK%"
echo ショートカットを起動しました。
pause
