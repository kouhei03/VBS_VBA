@echo off
chcp 65001 >nul
setlocal
set /p "HOST=接続先ホスト: "
set /p "PORT=VNCポート（通常 5900）: "
if "%PORT%"=="" set "PORT=5900"
where vncviewer.exe >nul 2>&1
if errorlevel 1 echo VNC Viewerが見つかりません。 & exit /b 1
start "" vncviewer.exe "%HOST%:%PORT%"
