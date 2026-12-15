@echo off
chcp 65001 >nul
setlocal
set /p "APP=起動するアプリの exe パス: "
set /p "MODE=互換モード（例: VISTA、WIN7）: "
if "%APP%"=="" exit /b 1
if not exist "%APP%" echo アプリが見つかりません。 & exit /b 1
if "%MODE%"=="" set "MODE=VISTA"
reg add "HKCU\SOFTWARE\Microsoft\Windows NT\CurrentVersion\AppCompatFlags\Layers" /v "%APP%" /t REG_SZ /d "WIN%MODE%" /f
start "" "%APP%"
echo 互換モード設定を適用して起動しました。
pause
