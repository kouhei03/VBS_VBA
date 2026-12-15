@echo off
chcp 65001 >nul
setlocal
powershell -NoProfile -Command "$p=Get-MpPreference; $p.ExclusionPath; $p.ExclusionExtension; $p.ExclusionProcess"
pause
