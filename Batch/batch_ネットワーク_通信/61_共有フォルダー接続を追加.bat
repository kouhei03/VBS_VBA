@echo off
chcp 65001 >nul
setlocal
set /p "UNC=共有フォルダー（例: \\server\share）: "
set /p "DRIVE=割り当てドライブ（例: Z:）: "
if "%UNC%"=="" exit /b 1
net use "%DRIVE%" "%UNC%" /persistent:yes
pause
