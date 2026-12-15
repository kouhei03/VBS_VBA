@echo off
chcp 65001 >nul
setlocal
set /p "YESBAT=はいの場合のBAT: "
set /p "NOBAT=いいえの場合のBAT: "
powershell -NoProfile -Command "Add-Type -AssemblyName PresentationFramework;$r=[System.Windows.MessageBox]::Show('処理を実行しますか?','確認','YesNo','Question');exit(if($r -eq 'Yes'){0}else{1})"
if not errorlevel 1 call "%YESBAT%" else call "%NOBAT%"
