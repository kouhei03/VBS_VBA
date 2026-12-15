@echo off
chcp 65001 >nul
setlocal
set /p "BAT=実行するBAT: "
powershell -NoProfile -Command "$n=Get-Date;$q=($n.Month-1)/3+[Math]::Floor((($n.Month-1)/3));$e=$n.Month-in(3,6,9,12)-and$n.AddDays(1).Month-ne$n.Month;exit($(if($e){0}else{1}))"
if not errorlevel 1 call "%BAT%"
