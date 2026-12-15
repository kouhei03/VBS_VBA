@echo off
chcp 65001 >nul
setlocal
set /p "DIR=登録するフォルダー: "
set /p "LINK=ショートカットフルパス: "
powershell -NoProfile -Command "$s=(New-Object -ComObject WScript.Shell).CreateShortcut('%LINK%');$s.TargetPath='%DIR%';$s.Save()"
