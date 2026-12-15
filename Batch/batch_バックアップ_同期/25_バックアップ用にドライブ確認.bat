@echo off
chcp 65001 >nul
setlocal
set /p "DRIVE=ドライブ（例: E:）: "
if exist "%DRIVE%\*" (echo ドライブは利用可能です。) else (echo ドライブが接続されていません。 & exit /b 1)
wmic logicaldisk where "Caption='%DRIVE%'" get Caption,VolumeName,Size,FreeSpace
