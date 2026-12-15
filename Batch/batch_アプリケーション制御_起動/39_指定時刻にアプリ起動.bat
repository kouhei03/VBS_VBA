@echo off
chcp 65001 >nul
setlocal
set /p "APP=起動するアプリの exe パス: "
set /p "WHEN=起動時刻（例: 18:30 または 2026-12-15 18:30）: "
if "%APP%"=="" exit /b 1
powershell -NoProfile -Command "$target=[datetime]::Parse('%WHEN%'); $now=Get-Date; if($target -le $now){$target=$target.AddDays(1)}; Write-Host ('起動予約: '+$target); Start-Sleep -Seconds [Math]::Ceiling(($target-$now).TotalSeconds); Start-Process -FilePath '%APP%'"
pause
