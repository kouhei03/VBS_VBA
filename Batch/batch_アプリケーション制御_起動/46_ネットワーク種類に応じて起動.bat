@echo off
chcp 65001 >nul
setlocal
set /p "APP=起動するアプリの exe パス: "
set /p "TYPE=許可する接続（CORPORATE/DOMAIN/PRIVATE/PUBLIC）: "
if not exist "%APP%" echo アプリが見つかりません。 & exit /b 1
powershell -NoProfile -Command "$profile=Get-NetConnectionProfile -ErrorAction SilentlyContinue | Select-Object -First 1; if(-not $profile){exit 1}; if($profile.NetworkCategory -match '%TYPE%' -or '%TYPE%' -ieq 'ALL'){Start-Process -FilePath '%APP%'}else{Write-Host ('現在のネットワーク区分: '+$profile.NetworkCategory)}"
pause
