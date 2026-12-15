@echo off
chcp 65001 >nul
setlocal
set /p "HOST=ホスト名: "
set /p "SERVER=DNSサーバー: "
set /p "TYPE=レコードタイプ（A/AAAA/MX/TXT/CNAME）: "
if "%TYPE%"=="" set "TYPE=A"
nslookup -type=%TYPE% "%HOST%" "%SERVER%"
pause
