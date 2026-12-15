@echo off
chcp 65001 >nul
setlocal
set /p "DIR=ソースフォルダー: "
powershell -NoProfile -Command "Get-ChildItem -LiteralPath '%DIR%' -Recurse -File -Include *.cs,*.java,*.js,*.ts,*.py,*.vb,*.bat | Select-String -Pattern 'TODO|FIXME|HACK' | Format-Table Path,LineNumber,Line -Wrap"
