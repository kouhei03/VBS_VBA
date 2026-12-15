@echo off
chcp 65001 >nul
setlocal
set /p "DRIVE=ドライブ（例: D:）: "
set /p "LABEL=新しいボリュームラベル: "
if "%DRIVE%"=="" exit /b 1
label "%DRIVE%" "%LABEL%"
pause
