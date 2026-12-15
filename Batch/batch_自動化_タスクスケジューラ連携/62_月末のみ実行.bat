@echo off
chcp 65001 >nul
setlocal
set /p "BAT=実行するBAT: "
powershell -NoProfile -Command "$n=Get-Date;$e=$n.AddDays(1).Month-ne$n.Month;exit($(if($e){0}else{1}))"
if not errorlevel 1 call "%BAT%"
