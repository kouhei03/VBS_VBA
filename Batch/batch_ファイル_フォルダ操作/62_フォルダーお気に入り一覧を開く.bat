@echo off
chcp 65001 >nul
setlocal
set "OUT=%USERPROFILE%\Desktop\folder_favorites.txt"
if exist "%OUT%" start "" notepad.exe "%OUT%" else echo 一覧がありません。
