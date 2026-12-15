@echo off
chcp 65001 >nul
setlocal
set /p "DIR=Gitリポジトリのパス: "
set "OUT=%USERPROFILE%\Desktop\git_log.txt"
cd /d "%DIR%"
git log --decorate --graph --oneline --all >"%OUT%"
start "" notepad.exe "%OUT%"
