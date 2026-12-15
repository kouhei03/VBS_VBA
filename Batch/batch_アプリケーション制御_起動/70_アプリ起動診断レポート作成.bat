@echo off
chcp 65001 >nul
setlocal
set /p "APP=診断対象の exe パス: "
set "OUT=%USERPROFILE%\Desktop\AppLaunchDiagnostic.txt"
echo アプリ起動診断 >"%OUT%"
echo 日時: %DATE% %TIME% >>"%OUT%"
echo 対象: %APP% >>"%OUT%"
if exist "%APP%" (echo ファイル存在: OK >>"%OUT%") else (echo ファイル存在: NG >>"%OUT%")
where %APP% >>"%OUT%" 2>&1
tasklist /V >>"%OUT%" 2>&1
systeminfo | findstr /i "OS Name OS Version System Type" >>"%OUT%"
echo レポートを作成しました: %OUT%
start "" notepad.exe "%OUT%"
