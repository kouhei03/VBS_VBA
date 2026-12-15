@echo off
chcp 65001 >nul
setlocal
set /p "SRC=同期元: "
set /p "DST=同期先: "
set "TRIES=3"
:retry
robocopy "%SRC%" "%DST%" /E /COPY:DAT /R:2 /W:2
if errorlevel 8 (set /a TRIES-=1 & if %TRIES% GTR 0 timeout /t 10 /nobreak >nul & goto retry)
pause
