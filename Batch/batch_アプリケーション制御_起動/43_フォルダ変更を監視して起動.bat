@echo off
chcp 65001 >nul
setlocal
set /p "WATCH=監視フォルダ: "
set /p "APP=起動するアプリの exe パス: "
if not exist "%WATCH%\*" echo 監視フォルダが見つかりません。 & exit /b 1
if not exist "%APP%" echo アプリが見つかりません。 & exit /b 1
powershell -NoProfile -Command "$w=New-Object IO.FileSystemWatcher('%WATCH%'); $w.IncludeSubdirectories=$true; $w.EnableRaisingEvents=$true; if(Wait-Event -Timeout 300){Start-Process -FilePath '%APP%'}else{Write-Host 'タイムアウトしました。'}"
pause
