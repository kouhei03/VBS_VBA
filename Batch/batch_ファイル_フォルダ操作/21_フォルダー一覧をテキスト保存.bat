@echo off
chcp 65001 >nul
setlocal
set /p "DIR=対象フォルダー: "
set "OUT=%USERPROFILE%\Desktop\folder_list.txt"
dir /ad /b "%DIR%" >"%OUT%"
