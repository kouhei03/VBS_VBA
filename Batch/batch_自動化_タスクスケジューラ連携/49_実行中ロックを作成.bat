@echo off
chcp 65001 >nul
setlocal
set "LOCK=%TEMP%\automation.lock"
if exist "%LOCK%" echo 多重起動を防止中です。 & exit /b 1
echo %DATE% %TIME%>"%LOCK%"
set /p "BAT=実行するBATのフルパス: "
call "%BAT%"
del /q "%LOCK%"
