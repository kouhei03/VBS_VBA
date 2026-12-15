@echo off
chcp 65001 >nul
setlocal
set /p "DRIVE=割り当てドライブまたはUNC: "
if "%DRIVE%"=="" exit /b 1
set "CONFIRM="
set /p "CONFIRM=接続を削除する場合は DELETE と入力: "
if /i not "%CONFIRM%"=="DELETE" exit /b 0
net use "%DRIVE%" /delete
pause
