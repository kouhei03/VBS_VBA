@echo off
chcp 65001 >nul
setlocal
set /p "HOSTS=ホスト名をカンマ区切りで入力: "
set /p "SCRIPT=リモートで実行するPowerShellスクリプト: "
if "%HOSTS%"=="" exit /b 1
powershell -NoProfile -Command "$hosts=$env:HOSTS -split ',' | ForEach-Object Trim; Invoke-Command -ComputerName $hosts -ScriptBlock { param($script) Invoke-Expression $script } -ArgumentList $env:SCRIPT"
pause
