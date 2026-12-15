@echo off
chcp 65001 >nul
setlocal
schtasks /Query /FO TABLE /V | findstr /i "backup バックアップ"
