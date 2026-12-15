@echo off
chcp 65001 >nul
setlocal
net session >nul 2>&1
if errorlevel 1 echo 管理者として実行してください。 & exit /b 1
set /p "PROCESS=監視するプロセス名（.exe なし）: "
set /p "SERVICE=停止するWindowsサービス名: "
if "%PROCESS%"=="" exit /b 1
tasklist /FI "IMAGENAME eq %PROCESS%.exe" 2>nul | find /i "%PROCESS%.exe" >nul
if errorlevel 1 echo 対象プロセスは起動していません。 & exit /b 1
:wait
tasklist /FI "IMAGENAME eq %PROCESS%.exe" 2>nul | find /i "%PROCESS%.exe" >nul
if not errorlevel 1 (timeout /t 5 /nobreak >nul & goto wait)
set "CONFIRM="
set /p "CONFIRM=サービスを停止する場合は STOP と入力: "
if /i "%CONFIRM%"=="STOP" net stop "%SERVICE%"
pause
