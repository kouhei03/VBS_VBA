@echo off
chcp 65001 >nul
setlocal
set /p "DIR=Pythonプロジェクトのパス: "
cd /d "%DIR%"
python -m pip freeze > requirements.freeze.txt
