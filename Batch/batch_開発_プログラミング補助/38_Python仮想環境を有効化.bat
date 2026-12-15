@echo off
chcp 65001 >nul
setlocal
set /p "DIR=プロジェクトのパス: "
set /p "ENV=仮想環境名: "
start "" cmd /k "cd /d ""%DIR%"" && call ""%DIR%\%ENV%\Scripts\activate.bat"""
