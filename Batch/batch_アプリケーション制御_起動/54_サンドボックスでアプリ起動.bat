@echo off
chcp 65001 >nul
setlocal
set /p "APP=起動するアプリの exe パス: "
where sandboxie-plus.exe >nul 2>&1
if errorlevel 1 (
  where SbieSvc.exe >nul 2>&1
  if errorlevel 1 echo Sandboxieが見つかりません。 & exit /b 1
)
set "BOX="
set /p "BOX=サンドボックス名（既定: DefaultBox）: "
if "%BOX%"=="" set "BOX=DefaultBox"
start "" /wait sandboxie-plus.exe /box:"%BOX%" "%APP%"
pause
