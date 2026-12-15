@echo off
chcp 65001 >nul
setlocal
set /p "XML=入力XMLファイル: "
powershell -NoProfile -Command "$x=New-Object Xml.XmlDocument;$x.Load('%XML%');$x.OuterXml"
