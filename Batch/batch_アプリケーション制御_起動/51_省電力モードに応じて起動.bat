@echo off
chcp 65001 >nul
setlocal
set /p "APP=起動するアプリの exe パス: "
if not exist "%APP%" echo アプリが見つかりません。 & exit /b 1
powershell -NoProfile -Command "$power=powercfg /getactivescheme; Write-Host $power; $answer=Read-Host '起動してもよい場合は YES と入力'; if($answer -ieq 'YES'){Start-Process -FilePath '%APP%'}"
pause
