@echo off
chcp 65001 >nul
setlocal
set /p "DIR=Gradleプロジェクトのパス: "
cd /d "%DIR%"
gradlew.bat test
