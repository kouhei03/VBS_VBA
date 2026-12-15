@echo off
chcp 65001 >nul
setlocal
set /p "TARGET=user@host: "
set /p "PORT=ポート（通常22）: "
if "%PORT%"=="" set "PORT=22"
if "%TARGET%"=="" exit /b 1
sftp -P %PORT% "%TARGET%"
