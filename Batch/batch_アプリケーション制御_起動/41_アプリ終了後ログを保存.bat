@echo off
chcp 65001 >nul
setlocal
set /p "APP=監視するアプリの exe パス: "
set /p "LOGDIR=ログ保存先フォルダ: "
if "%APP%"=="" exit /b 1
if not exist "%LOGDIR%\*" mkdir "%LOGDIR%"
for /f "delims=" %%A in ('powershell -NoProfile -Command "(Get-Date).ToString('yyyyMMdd_HHmmss')"') do set "STAMP=%%A"
start "" "%APP%"
for %%I in ("%APP%") do set "PROCESS=%%~nI"
powershell -NoProfile -Command "while(Get-Process -Name '%PROCESS%' -ErrorAction SilentlyContinue){Start-Sleep -Seconds 2}; Get-Process | Out-String | Set-Content -Encoding UTF8 '%LOGDIR%\process_%STAMP%.log'"
echo 終了時ログを保存しました。
