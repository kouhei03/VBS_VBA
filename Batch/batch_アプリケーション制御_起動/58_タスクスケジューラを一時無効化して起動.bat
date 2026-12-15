@echo off
chcp 65001 >nul
setlocal
set /p "TASK=タスク名または\フォルダ\タスク名: "
set /p "APP=起動するアプリの exe パス: "
if "%TASK%"=="" exit /b 1
schtasks /Change /TN "%TASK%" /DISABLE
if exist "%APP%" start "" "%APP%" else echo アプリが見つかりません。
echo タスクを無効化しました。処理後に有効化してください。
pause
