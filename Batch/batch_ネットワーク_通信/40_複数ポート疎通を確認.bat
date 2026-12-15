@echo off
chcp 65001 >nul
setlocal
set /p "HOST=ホスト名またはIP: "
set /p "PORTS=ポートをカンマ区切りで入力: "
if "%HOST%"=="" exit /b 1
powershell -NoProfile -Command "$ports=$env:PORTS -split ',' | ForEach-Object {[int]$_.Trim()}; foreach($p in $ports){$r=Test-NetConnection -ComputerName $env:HOST -Port $p -InformationLevel Quiet -WarningAction SilentlyContinue; Write-Host ('{0}:{1} {2}' -f $env:HOST,$p,$r)}"
pause
