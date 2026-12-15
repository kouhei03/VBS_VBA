@echo off
chcp 65001 >nul
setlocal
set /p "DIR=対象フォルダー: "
attrib -H /S /D "%DIR%\*"
