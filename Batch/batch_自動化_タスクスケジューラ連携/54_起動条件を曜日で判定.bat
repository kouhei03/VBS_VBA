@echo off
chcp 65001 >nul
setlocal
set /p "DAY=曜日（MON/TUE/WED/THU/FRI/SAT/SUN）: "
set /p "BAT=条件成立時に実行するBAT: "
for /f "delims=" %%D in ('powershell -NoProfile -Command "(Get-Date).ToString('ddd').ToUpper()"') do set "TODAY=%%D"
if /i "%TODAY:~0,3%"=="%DAY%" call "%BAT%"
