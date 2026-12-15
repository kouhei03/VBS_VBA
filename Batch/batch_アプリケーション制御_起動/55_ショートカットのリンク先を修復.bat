@echo off
chcp 65001 >nul
setlocal
set /p "LINK=ショートカット (.lnk) のパス: "
set /p "TARGET=修正後のリンク先 exe パス: "
if not exist "%LINK%" echo ショートカットが見つかりません。 & exit /b 1
if not exist "%TARGET%" echo リンク先が見つかりません。 & exit /b 1
powershell -NoProfile -Command "$sh=New-Object -ComObject WScript.Shell; $l=$sh.CreateShortcut('%LINK%'); $l.TargetPath='%TARGET%'; $l.Save(); Write-Host 'ショートカットを更新しました。'"
pause
