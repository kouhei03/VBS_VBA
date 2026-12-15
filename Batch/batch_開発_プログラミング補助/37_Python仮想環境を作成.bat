@echo off
chcp 65001 >nul
setlocal
set /p "DIR=プロジェクトのパス: "
set /p "ENV=仮想環境名（例: .venv）: "
if "%ENV%"=="" set "ENV=.venv"
cd /d "%DIR%"
python -m venv "%ENV%"
