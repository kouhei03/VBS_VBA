@echo off
chcp 65001 >nul
setlocal
set /p "DIR=削除するフォルダー: "
set "CONFIRM="
set /p "CONFIRM=フォルダーを削除する場合は DELETE と入力: "
if /i not "%CONFIRM%"=="DELETE" exit /b 0
if exist "%DIR%\*" rd /s /q "%DIR%"
