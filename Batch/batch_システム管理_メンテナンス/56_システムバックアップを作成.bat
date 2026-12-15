@echo off
chcp 65001 >nul
setlocal
net session >nul 2>&1
if errorlevel 1 echo 管理者として実行してください。 & exit /b 1
set /p "BACKUP=バックアップ先ドライブ（例: D:）: "
if "%BACKUP%"=="" exit /b 1
set "CONFIRM="
set /p "CONFIRM=バックアップを開始する場合は BACKUP と入力: "
if /i not "%CONFIRM%"=="BACKUP" exit /b 0
wbadmin start backup -backupTarget:%BACKUP% -include:C: -quiet
