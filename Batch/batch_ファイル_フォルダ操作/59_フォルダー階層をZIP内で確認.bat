@echo off
chcp 65001 >nul
setlocal
set /p "ZIP=ZIPファイル: "
powershell -NoProfile -Command "Expand-Archive -LiteralPath '%ZIP%' -DestinationPath ([IO.Path]::GetTempPath()+[guid]::NewGuid()) -Force -PassThru | Select-Object FullName"
