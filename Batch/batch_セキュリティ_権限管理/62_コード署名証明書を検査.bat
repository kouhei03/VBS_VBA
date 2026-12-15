@echo off
chcp 65001 >nul
setlocal
set /p "FILE=検査する実行ファイルのフルパス: "
if not exist "%FILE%" echo ファイルが見つかりません。 & exit /b 1
powershell -NoProfile -Command "Get-AuthenticodeSignature -FilePath '%FILE%' | Format-List"
pause
