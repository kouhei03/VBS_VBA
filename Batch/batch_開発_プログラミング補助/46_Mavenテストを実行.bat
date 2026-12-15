@echo off
chcp 65001 >nul
setlocal
set /p "DIR=Mavenプロジェクトのパス: "
cd /d "%DIR%"
mvn test
