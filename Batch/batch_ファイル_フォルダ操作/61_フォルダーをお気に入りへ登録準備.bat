@echo off
chcp 65001 >nul
setlocal
set /p "DIR=登録するフォルダー: "
set "OUT=%USERPROFILE%\Desktop\folder_favorites.txt"
echo %DIR%>>"%OUT%"
