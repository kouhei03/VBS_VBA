@echo off
chcp 65001 >nul
setlocal
set /p "DIR=対象フォルダー: "
set "OUT=%USERPROFILE%\Desktop\tree_list.txt"
tree "%DIR%" /f /a >"%OUT%"
