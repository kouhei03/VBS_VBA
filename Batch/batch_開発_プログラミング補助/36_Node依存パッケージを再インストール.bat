@echo off
chcp 65001 >nul
setlocal
set /p "DIR=Node.jsプロジェクトのパス: "
cd /d "%DIR%"
if exist package-lock.json npm ci else npm install
