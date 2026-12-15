@echo off
chcp 65001 >nul
setlocal
set /p "DIR=対象フォルダー: "
attrib -R -H -S /S /D "%DIR%\*"
