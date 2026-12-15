@echo off
chcp 65001 >nul
setlocal
set /p "INF=INFファイルのフルパス: "
if not exist "%INF%" echo INFファイルが見つかりません。 & exit /b 1
pnputil /add-driver "%INF%" /install
pause
