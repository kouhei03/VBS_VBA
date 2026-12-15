@echo off
chcp 65001 >nul
setlocal
set /p "PROCESS=監視するプロセス名（.exeなし）: "
set /p "BAT=停止後に実行するBAT: "
:wait
tasklist /FI "IMAGENAME eq %PROCESS%.exe" | find /i "%PROCESS%.exe" >nul
if not errorlevel 1 (timeout /t 5 /nobreak >nul & goto wait)
call "%BAT%"
