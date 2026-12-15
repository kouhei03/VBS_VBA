@echo off
chcp 65001 >nul
setlocal
set /p "DIR=Node.jsプロジェクトのパス: "
cd /d "%DIR%"
npx prettier --write .
