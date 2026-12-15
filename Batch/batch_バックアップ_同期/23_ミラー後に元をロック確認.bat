@echo off
chcp 65001 >nul
setlocal
set /p "SRC=バックアップ元: "
set /p "DST=バックアップ先: "
robocopy "%SRC%" "%DST%" /MIR /COPY:DAT /R:2 /W:2
powershell -NoProfile -Command "Get-ChildItem -LiteralPath '%SRC%' -Recurse -File -ErrorAction SilentlyContinue | ForEach-Object {try{$s=[IO.File]::Open($_.FullName,'Open','Read','ReadWrite');$s.Close()}catch{Write-Host ('ロック疑い: '+$_.FullName)}}"
