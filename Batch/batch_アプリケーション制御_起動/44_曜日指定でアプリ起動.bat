@echo off
chcp 65001 >nul
setlocal
set /p "DAY=曜日（MON/TUE/WED/THU/FRI/SAT/SUN または ALL）: "
set /p "APP=起動するアプリの exe パス: "
if not exist "%APP%" echo アプリが見つかりません。 & exit /b 1
for /f "delims=" %%A in ('powershell -NoProfile -Command "(Get-Culture).DateTimeFormat.GetShortestDayName((Get-Date).DayOfWeek)"') do set "TODAY=%%A"
echo 今日: %TODAY%
if /i "%DAY%"=="ALL" goto launch
if /i "%TODAY:~0,3%"=="%DAY%" goto launch
echo 指定曜日ではないため起動しません。 & exit /b 0
:launch
start "" "%APP%"
pause
