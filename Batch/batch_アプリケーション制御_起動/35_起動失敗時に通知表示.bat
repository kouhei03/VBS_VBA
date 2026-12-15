@echo off
chcp 65001 >nul
setlocal
set /p "APP=起動するアプリの exe パス: "
if "%APP%"=="" exit /b 1
if not exist "%APP%" (
  powershell -NoProfile -Command "Add-Type -AssemblyName PresentationFramework; [System.Windows.MessageBox]::Show('アプリが見つかりません。','起動失敗','OK','Error')"
  exit /b 1
)
start "" "%APP%"
if errorlevel 1 powershell -NoProfile -Command "Add-Type -AssemblyName PresentationFramework; [System.Windows.MessageBox]::Show('起動要求に失敗しました。','起動失敗','OK','Error')" else echo 起動要求を送信しました。
pause
