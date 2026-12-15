@echo off
chcp 65001 >nul
setlocal
set /p "DIR=診断対象フォルダー: "
set "OUT=%USERPROFILE%\Desktop\folder_diagnostic.txt"
echo フォルダー診断 >"%OUT%"
echo 対象: %DIR% >>"%OUT%"
dir /a /s "%DIR%" >>"%OUT%" 2>&1
start "" notepad.exe "%OUT%"
