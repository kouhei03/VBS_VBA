@echo off
chcp 65001 >nul
setlocal
taskkill /F /T /IM kubectl.exe
