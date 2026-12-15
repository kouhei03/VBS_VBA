@echo off
chcp 65001 >nul
setlocal
set /p "DIR=.NETプロジェクトのパス: "
cd /d "%DIR%"
dotnet restore
