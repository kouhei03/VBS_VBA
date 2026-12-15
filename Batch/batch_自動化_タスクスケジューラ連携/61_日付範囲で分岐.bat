@echo off
chcp 65001 >nul
setlocal
set /p "FROM=開始日（YYYY-MM-DD）: "
set /p "TO=終了日（YYYY-MM-DD）: "
set /p "BAT=期間内に実行するBAT: "
powershell -NoProfile -Command "$n=Get-Date;$f=[datetime]'%FROM%';$t=[datetime]'%TO%';exit($(if($n-ge$f-and$n-le$t){0}else{1}))"
if not errorlevel 1 call "%BAT%"
