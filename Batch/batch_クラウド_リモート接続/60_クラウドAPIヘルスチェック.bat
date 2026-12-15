@echo off
chcp 65001 >nul
setlocal
set /p "URL=ヘルスチェックURL: "
set /p "OUT=結果保存先テキスト（任意）: "
if "%URL%"=="" exit /b 1
if "%OUT%"=="" (
  powershell -NoProfile -Command "$r=Invoke-WebRequest -Uri '%URL%' -UseBasicParsing -TimeoutSec 30; Write-Host ('Status: '+[int]$r.StatusCode); Write-Host ('Elapsed: '+$r.Headers.Date)"
) else (
  powershell -NoProfile -Command "$r=Invoke-WebRequest -Uri '%URL%' -UseBasicParsing -TimeoutSec 30 -ErrorAction Stop; ('Status={0}' -f [int]$r.StatusCode), ('Time={0}' -f (Get-Date).ToString('s')), ('URL=%URL%') | Set-Content -Encoding UTF8 '%OUT%'; Get-Content '%OUT%'"
)
