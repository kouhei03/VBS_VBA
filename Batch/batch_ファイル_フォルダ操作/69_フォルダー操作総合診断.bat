@echo off
chcp 65001 >nul
setlocal
set /p "DIR=診断対象フォルダー: "
set "OUT=%USERPROFILE%\Desktop\folder_operation_diagnostic.txt"
powershell -NoProfile -Command "$d='%DIR%'; [pscustomobject]@{Path=$d;Files=(Get-ChildItem -LiteralPath $d -Recurse -File -ErrorAction SilentlyContinue).Count;Directories=(Get-ChildItem -LiteralPath $d -Recurse -Directory -ErrorAction SilentlyContinue).Count;Bytes=(Get-ChildItem -LiteralPath $d -Recurse -File -ErrorAction SilentlyContinue | Measure-Object Length -Sum).Sum} | Format-List" >"%OUT%"
start "" notepad.exe "%OUT%"
