@echo off
chcp 65001 >nul
setlocal
set /p "LOG=監視ログ: "
set /p "TEXT=検知キーワード: "
powershell -NoProfile -Command "Get-Content -LiteralPath '%LOG%' -Wait -Tail 20 | ForEach-Object {if($_ -like '*%TEXT%*'){Write-Host ('検知: '+$_)}}"
