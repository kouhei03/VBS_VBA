@echo off
chcp 65001 >nul
setlocal
set /p "DIR=対象フォルダー: "
set "OUT=%USERPROFILE%\Desktop\file_list.txt"
dir /a-d /b /s "%DIR%" >"%OUT%"
