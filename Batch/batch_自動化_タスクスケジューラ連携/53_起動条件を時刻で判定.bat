@echo off
chcp 65001 >nul
setlocal
set /p "FROM=開始時刻（HH:mm）: "
set /p "TO=終了時刻（HH:mm）: "
set /p "BAT=条件成立時に実行するBAT: "
powershell -NoProfile -Command "$n=(Get-Date).TimeOfDay;$f=[TimeSpan]::Parse('%FROM%');$t=[TimeSpan]::Parse('%TO%');if($f-le$t){$ok=$n-ge$f-and$n-lt$t}else{$ok=$n-ge$f-or$n-lt$t};exit($(if($ok){0}else{1}))"
if not errorlevel 1 call "%BAT%"
