@echo off
chcp 65001 >nul
setlocal
set /p "TARGET=ファイルまたはフォルダーのフルパス: "
if not exist "%TARGET%" echo 対象が見つかりません。 & exit /b 1
icacls "%TARGET%"
pause
