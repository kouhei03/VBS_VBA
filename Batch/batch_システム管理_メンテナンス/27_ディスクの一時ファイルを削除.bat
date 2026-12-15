@echo off
chcp 65001 >nul
setlocal
set "CONFIRM="
set /p "CONFIRM=一時ファイルを削除する場合は CLEAN と入力: "
if /i not "%CONFIRM%"=="CLEAN" exit /b 0
del /q /f /s "%TEMP%\*" >nul 2>&1
for /d %%D in ("%TEMP%\*") do rd /s /q "%%D" >nul 2>&1
echo ユーザーの一時フォルダーを整理しました。
pause
