@echo off
chcp 65001 >nul
setlocal
set /p "DIR=ログフォルダー: "
set "OUT=%USERPROFILE%\Desktop\logs.zip"
powershell -NoProfile -Command "Compress-Archive -LiteralPath (Get-ChildItem -LiteralPath '%DIR%' -File).FullName -DestinationPath '%OUT%' -Force"
