@echo off
chcp 65001 >nul
setlocal
set /p "BAT=実行するBATのフルパス: "
set /p "TRIES=再試行回数: "
set /a COUNT=%TRIES% 2>nul
if %COUNT% LSS 1 set /a COUNT=1
:retry
call "%BAT%"
if not errorlevel 1 exit /b 0
set /a COUNT-=1
if %COUNT% GTR 0 timeout /t 10 /nobreak >nul & goto retry
exit /b 1
