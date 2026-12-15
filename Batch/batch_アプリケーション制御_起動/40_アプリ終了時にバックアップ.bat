@echo off
chcp 65001 >nul
setlocal
set /p "PROCESS=監視するプロセス名（.exe なし）: "
set /p "SOURCE=バックアップ元フォルダ: "
set /p "DEST=バックアップ先フォルダ: "
if "%PROCESS%"=="" exit /b 1
tasklist /FI "IMAGENAME eq %PROCESS%.exe" 2>nul | find /i "%PROCESS%.exe" >nul
if errorlevel 1 echo 対象プロセスは起動していません。 & exit /b 1
:wait
tasklist /FI "IMAGENAME eq %PROCESS%.exe" 2>nul | find /i "%PROCESS%.exe" >nul
if not errorlevel 1 (timeout /t 5 /nobreak >nul & goto wait)
if exist "%SOURCE%\*" robocopy "%SOURCE%" "%DEST%" /E /R:1 /W:1
pause
