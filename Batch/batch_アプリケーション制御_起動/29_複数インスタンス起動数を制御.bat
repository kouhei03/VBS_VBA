@echo off
chcp 65001 >nul
setlocal
set /p "PROCESS=プロセス名（.exe なし）: "
set /p "APP=起動するアプリの exe パス: "
set /p "MAX=許容する最大インスタンス数: "
if "%PROCESS%"=="" exit /b 1
set /a LIMIT=%MAX% 2>nul
if %LIMIT% LSS 1 set /a LIMIT=1
for /f %%A in ('powershell -NoProfile -Command "(Get-Process -Name '%PROCESS%' -ErrorAction SilentlyContinue | Measure-Object).Count"') do set "COUNT=%%A"
echo 現在のインスタンス数: %COUNT%
if %COUNT% GEQ %LIMIT% (echo 上限に達しています。 & exit /b 1)
if exist "%APP%" start "" "%APP%" else echo アプリが見つかりません。
pause
