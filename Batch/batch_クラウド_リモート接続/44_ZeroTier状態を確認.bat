@echo off
chcp 65001 >nul
setlocal
where zerotier-cli >nul 2>&1
if errorlevel 1 echo ZeroTier CLIが必要です。 & exit /b 1
zerotier-cli status
zerotier-cli listnetworks
pause
