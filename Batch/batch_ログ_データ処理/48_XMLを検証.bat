@echo off
chcp 65001 >nul
setlocal
set /p "XML=入力XMLファイル: "
powershell -NoProfile -Command "try{$x=New-Object Xml.XmlDocument;$x.PreserveWhitespace=$true;$x.Load('%XML%');Write-Host 'XMLは有効です。'}catch{Write-Error $_}"
