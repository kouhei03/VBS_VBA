@echo off
chcp 65001 >nul
setlocal
where aws >nul 2>&1
if errorlevel 1 echo AWS CLIが必要です。 & exit /b 1
set /p "FUNCTION=Lambda関数名またはARN: "
set /p "REGION=リージョン: "
set /p "PAYLOAD=JSONペイロードファイルのフルパス: "
set "OUT=%TEMP%\lambda-result.json"
if not exist "%PAYLOAD%" echo JSONペイロードファイルが見つかりません。 & exit /b 1
aws lambda invoke --function-name "%FUNCTION%" --region "%REGION%" --cli-binary-format raw-in-base64-out --payload "file://%PAYLOAD%" "%OUT%"
if exist "%OUT%" start "" notepad.exe "%OUT%"
