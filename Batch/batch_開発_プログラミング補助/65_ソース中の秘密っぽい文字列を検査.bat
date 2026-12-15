@echo off
chcp 65001 >nul
setlocal
set /p "DIR=ソースフォルダー: "
powershell -NoProfile -Command "Get-ChildItem -LiteralPath '%DIR%' -Recurse -File -Include *.cs,*.java,*.js,*.ts,*.py,*.json,*.config,*.env | Select-String -Pattern '(password|secret|api[_-]?key|token)\s*[=:]' -CaseSensitive:$false | Format-Table Path,LineNumber,Line -Wrap"
