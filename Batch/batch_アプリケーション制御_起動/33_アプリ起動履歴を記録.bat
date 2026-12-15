@echo off
chcp 65001 >nul
setlocal
set "LOG=%USERPROFILE%\AppLaunchHistory.log"
set /p "APP=起動するアプリの exe パス: "
if "%APP%"=="" exit /b 1
if not exist "%APP%" echo アプリが見つかりません。 & exit /b 1
for /f "tokens=1-3 delims=/" %%A in ("%date%") do set "TODAY=%%A-%%B-%%C"
for /f "tokens=1-2 delims=: " %%A in ("%time%") do set "NOW=%%A:%%B"
>>"%LOG%" echo %TODAY% %NOW%|%APP%|%USERNAME%
start "" "%APP%"
echo 履歴を記録しました: %LOG%
pause
