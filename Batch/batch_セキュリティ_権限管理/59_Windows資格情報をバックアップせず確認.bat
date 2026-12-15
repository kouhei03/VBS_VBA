@echo off
chcp 65001 >nul
setlocal
echo 資格情報マネージャーを開きます。
rundll32.exe keymgr.dll,KRShowKeyMgr
