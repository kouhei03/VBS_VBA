@echo off
chcp 65001 >nul
setlocal
where ssh-keygen >nul 2>&1
if errorlevel 1 echo OpenSSHが必要です。 & exit /b 1
set /p "NAME=鍵名（例: cloud_prod）: "
set /p "KEYDIR=保存フォルダ（既定は .ssh）: "
if "%NAME%"=="" exit /b 1
if "%KEYDIR%"=="" set "KEYDIR=%USERPROFILE%\.ssh"
if not exist "%KEYDIR%" mkdir "%KEYDIR%"
ssh-keygen -t ed25519 -f "%KEYDIR%\%NAME%" -C "%USERNAME%@%COMPUTERNAME%"
pause
