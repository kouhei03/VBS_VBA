@echo off
chcp 65001 >nul
setlocal
if exist "%SystemRoot%\Minidump" (
  dir /a /b /o-d "%SystemRoot%\Minidump\*.dmp"
) else echo Minidumpフォルダーがありません。
pause
