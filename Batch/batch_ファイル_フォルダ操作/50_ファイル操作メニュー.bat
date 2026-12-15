@echo off
chcp 65001 >nul
setlocal
echo 1: ファイル一覧
echo 2: フォルダー一覧
echo 3: ファイル数集計
set /p "ACTION=操作を選択 (1-3): "
set /p "DIR=対象フォルダー: "
if "%ACTION%"=="1" dir /a-d /b /s "%DIR%"
if "%ACTION%"=="2" dir /ad /b /s "%DIR%"
if "%ACTION%"=="3" dir /a-d /s "%DIR%" | findstr /i "File(s)"
