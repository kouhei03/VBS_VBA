@echo off
chcp 65001 >nul
setlocal
set /p "DRIVE=切断するドライブ（例: E:）: "
set "CONFIRM="
set /p "CONFIRM=切断する場合は EJECT と入力: "
if /i not "%CONFIRM%"=="EJECT" exit /b 0
powershell -NoProfile -Command "(New-Object -ComObject Shell.Application).NameSpace(17).ParseName('%DRIVE%').InvokeVerb('Eject')"
