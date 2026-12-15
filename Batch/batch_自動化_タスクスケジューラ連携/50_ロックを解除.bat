@echo off
chcp 65001 >nul
setlocal
set "LOCK=%TEMP%\automation.lock"
if exist "%LOCK%" del /q "%LOCK%"
echo ロックを解除しました。
