@echo off
chcp 65001 >nul
setlocal
set /p "DRIVE=ドライブ（例: E:）: "
chkdsk %DRIVE% /scan
